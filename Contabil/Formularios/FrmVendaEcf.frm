VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVendaEcf 
   Appearance      =   0  'Flat
   Caption         =   "Cadastro de Faturamento - ECF"
   ClientHeight    =   6375
   ClientLeft      =   120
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
   Icon            =   "FrmVendaEcf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame Frame1 
      Height          =   5925
      Left            =   30
      TabIndex        =   0
      Top             =   420
      Width           =   11385
      _Version        =   65536
      _ExtentX        =   20082
      _ExtentY        =   10451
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
      Begin Threed.SSFrame FraEcf 
         DragMode        =   1  'Automatic
         Height          =   3795
         Left            =   11100
         TabIndex        =   157
         Top             =   5430
         Width           =   10500
         _Version        =   65536
         _ExtentX        =   18521
         _ExtentY        =   6703
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin Threed.SSCommand CmdEmissao 
            Height          =   1800
            Index           =   1
            Left            =   1860
            TabIndex        =   158
            Top             =   1300
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   3175
            _StockProps     =   78
            ForeColor       =   255
            AutoSize        =   1
            Picture         =   "FrmVendaEcf.frx":030A
         End
         Begin Threed.SSCommand CmdEmissao 
            Height          =   1800
            Index           =   0
            Left            =   100
            TabIndex        =   159
            Top             =   1300
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   3175
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmVendaEcf.frx":7268
         End
         Begin Threed.SSCommand CmdEmissao 
            Height          =   1800
            Index           =   2
            Left            =   3610
            TabIndex        =   160
            Top             =   1300
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   3175
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmVendaEcf.frx":8FFA
         End
         Begin Threed.SSCommand CmdSair 
            Height          =   1800
            Left            =   8900
            TabIndex        =   168
            Top             =   1300
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   3175
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmVendaEcf.frx":A78C
         End
         Begin Threed.SSCommand CmdEmissao 
            Height          =   1800
            Index           =   3
            Left            =   5390
            TabIndex        =   170
            Top             =   1300
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   3175
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmVendaEcf.frx":C05E
         End
         Begin Threed.SSCommand CmdEmissao 
            Height          =   1800
            Index           =   4
            Left            =   7170
            TabIndex        =   172
            Top             =   1300
            Width           =   1500
            _Version        =   65536
            _ExtentX        =   2646
            _ExtentY        =   3175
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmVendaEcf.frx":D3B6
         End
         Begin VB.Label LblEmissao 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Cancelar Ultimo Cupom"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   550
            Index           =   5
            Left            =   5390
            TabIndex        =   169
            Top             =   700
            Width           =   1500
         End
         Begin VB.Label LblEmissao 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Abrir Gaveta"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   550
            Index           =   4
            Left            =   7170
            TabIndex        =   171
            Top             =   700
            Width           =   1500
         End
         Begin VB.Label LblEmissao 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Sair"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   550
            Index           =   3
            Left            =   8900
            TabIndex        =   167
            Top             =   700
            Width           =   1500
         End
         Begin VB.Label LblEmissao 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Emissão do Cupom"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   550
            Index           =   1
            Left            =   1860
            TabIndex        =   163
            Top             =   700
            Width           =   1500
         End
         Begin VB.Label LblEmissao 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Leitura X"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   550
            Index           =   0
            Left            =   100
            TabIndex        =   162
            Top             =   700
            Width           =   1500
         End
         Begin VB.Label LblEmissao 
            Alignment       =   2  'Center
            BackColor       =   &H80000018&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Leitura Z"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   550
            Index           =   2
            Left            =   3610
            TabIndex        =   161
            Top             =   700
            Width           =   1500
         End
      End
      Begin VB.Frame FraDistribuicao 
         Height          =   5000
         Left            =   10920
         TabIndex        =   179
         Top             =   5070
         Visible         =   0   'False
         Width           =   10815
         Begin VB.CommandButton CmdDistrOk 
            Caption         =   "&Ok"
            Height          =   600
            Left            =   330
            TabIndex        =   209
            Top             =   4110
            Width           =   10290
         End
         Begin VB.ListBox ListaDistrNegativa 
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
            Left            =   330
            TabIndex        =   208
            Top             =   1470
            Width           =   10275
         End
         Begin VBUProgressBarControl.VBUProgress TermometroDist1 
            Height          =   345
            Left            =   930
            Top             =   3000
            Visible         =   0   'False
            Width           =   10005
            _ExtentX        =   17648
            _ExtentY        =   609
            BackColor       =   16777215
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FillColor       =   255
            Picture         =   "FrmVendaEcf.frx":373A8
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VBUProgressBarControl.VBUProgress TermometroDist2 
            Height          =   345
            Left            =   930
            Top             =   3495
            Visible         =   0   'False
            Width           =   10005
            _ExtentX        =   17648
            _ExtentY        =   609
            BackColor       =   16777215
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FillColor       =   65535
            Picture         =   "FrmVendaEcf.frx":373C4
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Label LblDistribuicao 
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "PRODUTO DESCRIÇÃO                                 A DISTRIBUIR   DISTRIBUIDO         SALDO"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   330
            TabIndex        =   210
            Top             =   1260
            Width           =   10275
         End
         Begin VB.Label LblDistTermometro1 
            AutoSize        =   -1  'True
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "ECFS :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   330
            Left            =   105
            TabIndex        =   182
            Top             =   3000
            Width           =   840
         End
         Begin VB.Label LblDistTermometro2 
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "SEQ.:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000040&
            Height          =   345
            Left            =   100
            TabIndex        =   181
            Top             =   3500
            Width           =   810
         End
         Begin VB.Label LblDistMsn 
            Alignment       =   2  'Center
            Caption         =   "LblDistMsn"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   21.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   945
            Left            =   1290
            TabIndex        =   180
            Top             =   510
            Width           =   8175
         End
      End
      Begin VB.Frame FraAnalise 
         Height          =   5895
         Left            =   10740
         TabIndex        =   183
         Top             =   4920
         Visible         =   0   'False
         Width           =   11325
         Begin VB.ListBox ListaEmpresa 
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
            Left            =   240
            TabIndex        =   206
            Top             =   420
            Width           =   3075
         End
         Begin VB.CommandButton CmdAnaliseAjustar 
            Caption         =   "&Ajustar e Carregar Produtos com Diferença"
            Height          =   930
            Left            =   180
            TabIndex        =   192
            Top             =   4830
            Width           =   3000
         End
         Begin VB.ListBox ListaAnaliseEcf 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   7100
            TabIndex        =   200
            ToolTipText     =   "Duplo Click para Analisar Ecf"
            Top             =   4740
            Width           =   4000
         End
         Begin VB.ListBox ListaAnaliseProduto 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   3600
            TabIndex        =   198
            ToolTipText     =   "Duplo Click para Analisar Ecf"
            Top             =   4740
            Width           =   3400
         End
         Begin VB.CheckBox ChkAnalise 
            Caption         =   "Analisar Gems"
            Height          =   285
            Left            =   660
            TabIndex        =   197
            Top             =   3630
            Value           =   1  'Checked
            Width           =   1365
         End
         Begin VB.ListBox ListaAnaliseGems 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1056
            Left            =   3600
            TabIndex        =   195
            ToolTipText     =   "Duplo Click para Analisar Produtos"
            Top             =   3150
            Width           =   7515
         End
         Begin VB.OptionButton OptAnalise 
            Caption         =   "Somente com Diferença"
            Height          =   280
            Index           =   1
            Left            =   1350
            TabIndex        =   189
            Top             =   3100
            Value           =   -1  'True
            Width           =   2025
         End
         Begin VB.OptionButton OptAnalise 
            Caption         =   "Geral"
            Height          =   280
            Index           =   0
            Left            =   300
            TabIndex        =   188
            Top             =   3100
            Width           =   855
         End
         Begin VB.ListBox ListaAnalise 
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
            Left            =   3600
            TabIndex        =   194
            Top             =   300
            Width           =   7515
         End
         Begin VB.TextBox TxtAnaliseMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2085
            MaxLength       =   10
            TabIndex        =   185
            Top             =   2280
            Width           =   1200
         End
         Begin VB.TextBox TxtAnaliseMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2085
            MaxLength       =   10
            TabIndex        =   187
            Top             =   2670
            Width           =   1200
         End
         Begin VB.CommandButton CmdAnaliseOk 
            Caption         =   "&Ok"
            Height          =   600
            Left            =   180
            TabIndex        =   190
            Top             =   4110
            Width           =   1500
         End
         Begin VB.CommandButton CmdAnaliseCancel 
            Caption         =   "&Cancelar"
            Height          =   600
            Left            =   1680
            TabIndex        =   191
            Top             =   4110
            Width           =   1500
         End
         Begin VB.Label Label17 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "EMPRESAS"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   240
            TabIndex        =   207
            Top             =   210
            Width           =   3075
         End
         Begin VB.Label Label16 
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "REGISTRO ECF      QTD       VALOR"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   7100
            TabIndex        =   201
            Top             =   4500
            Width           =   4000
         End
         Begin VB.Label Label15 
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "PRODUTOS      QTD       VALOR"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3600
            TabIndex        =   199
            Top             =   4500
            Width           =   3400
         End
         Begin VB.Label Label14 
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "  DATA          QTD.ECF        VR.ECF     QTD.GEMS       VR.GEMS OBS."
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3600
            TabIndex        =   196
            Top             =   2910
            Width           =   7515
         End
         Begin VB.Label Label12 
            BackColor       =   &H8000000D&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "ECF   DATA           VR ECF    VR.FISCAIS  VR. PRODUTOS  OBSERV."
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3600
            TabIndex        =   193
            Top             =   120
            Width           =   7515
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "&Data Inicial  :"
            Height          =   210
            Left            =   285
            TabIndex        =   184
            Top             =   2280
            Width           =   900
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "&Data Final  :"
            Height          =   210
            Left            =   285
            TabIndex        =   186
            Top             =   2670
            Width           =   840
         End
      End
      Begin VB.Frame FraImportar 
         Height          =   5000
         Left            =   10380
         TabIndex        =   173
         Top             =   4530
         Visible         =   0   'False
         Width           =   11055
         Begin VBUProgressBarControl.VBUProgress Termometro1 
            Height          =   350
            Left            =   1050
            Top             =   3000
            Visible         =   0   'False
            Width           =   9780
            _ExtentX        =   17251
            _ExtentY        =   609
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
            Picture         =   "FrmVendaEcf.frx":373E0
            Value           =   50
         End
         Begin VB.Frame Frame3 
            Height          =   800
            Left            =   150
            TabIndex        =   213
            Top             =   4020
            Width           =   10700
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   2
               Left            =   200
               TabIndex        =   214
               Top             =   450
               Width           =   1500
               _Version        =   65536
               _ExtentX        =   2646
               _ExtentY        =   353
               _StockProps     =   78
               Caption         =   "GZ Sistemas"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   0
               Left            =   200
               TabIndex        =   215
               Top             =   200
               Width           =   1500
               _Version        =   65536
               _ExtentX        =   2646
               _ExtentY        =   353
               _StockProps     =   78
               Caption         =   "Simus - BR 500"
               ForeColor       =   255
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   1
               Left            =   2800
               TabIndex        =   216
               Top             =   180
               Width           =   1890
               _Version        =   65536
               _ExtentX        =   3334
               _ExtentY        =   344
               _StockProps     =   78
               Caption         =   "Tecnix/Betasys - Plu"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Value           =   -1  'True
            End
            Begin Threed.SSOption OptMarca 
               Height          =   195
               Index           =   3
               Left            =   2800
               TabIndex        =   217
               Top             =   450
               Width           =   1800
               _Version        =   65536
               _ExtentX        =   3175
               _ExtentY        =   344
               _StockProps     =   78
               Caption         =   "Simus - e_conect"
               ForeColor       =   8388736
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin Threed.SSCommand CmdOkMarca 
               Height          =   540
               Left            =   5940
               TabIndex        =   218
               ToolTipText     =   "EFETIVAR"
               Top             =   180
               Width           =   4600
               _Version        =   65536
               _ExtentX        =   8114
               _ExtentY        =   952
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":373FC
            End
         End
         Begin VBUProgressBarControl.VBUProgress Termometro2 
            Height          =   345
            Left            =   1050
            Top             =   3500
            Visible         =   0   'False
            Width           =   9780
            _ExtentX        =   17251
            _ExtentY        =   609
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
            Picture         =   "FrmVendaEcf.frx":37CD6
            FillStyle       =   1
            Value           =   50
         End
         Begin VB.Label LblTermometro2 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "SEQ"
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000009&
            Height          =   360
            Left            =   150
            TabIndex        =   175
            Top             =   3500
            Width           =   900
         End
         Begin VB.Label LblTermometro1 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "ECFS"
            BeginProperty Font 
               Name            =   "Courier"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000009&
            Height          =   360
            Left            =   150
            TabIndex        =   174
            Top             =   3000
            Width           =   900
         End
         Begin VB.Label LblMsn 
            Alignment       =   2  'Center
            Caption         =   "LblMsn"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   21.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   945
            Left            =   1800
            TabIndex        =   176
            Top             =   240
            Width           =   8175
         End
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4800
         Left            =   270
         TabIndex        =   1
         Top             =   330
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   8467
         _Version        =   393216
         Style           =   1
         Tabs            =   6
         Tab             =   4
         TabsPerRow      =   6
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
         TabCaption(0)   =   "          Cadastro        "
         TabPicture(0)   =   "FrmVendaEcf.frx":37CF2
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "FraCadastroTab"
         Tab(0).Control(1)=   "LblBloqueio"
         Tab(0).ControlCount=   2
         TabCaption(1)   =   "      Produtos  Fiscais    "
         TabPicture(1)   =   "FrmVendaEcf.frx":37D0E
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraProdutoTab"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "           Fiscais           "
         TabPicture(2)   =   "FrmVendaEcf.frx":37D2A
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraFiscaisPrincipal"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "        Observações      "
         TabPicture(3)   =   "FrmVendaEcf.frx":37D46
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraObservacaoTab"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "  Produtos Quantidade  "
         TabPicture(4)   =   "FrmVendaEcf.frx":37D62
         Tab(4).ControlEnabled=   -1  'True
         Tab(4).Control(0)=   "FraProdPrincipal"
         Tab(4).Control(0).Enabled=   0   'False
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "       Distribução      "
         TabPicture(5)   =   "FrmVendaEcf.frx":37D7E
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "ListaDistribuicao"
         Tab(5).Control(1)=   "Label4"
         Tab(5).ControlCount=   2
         Begin VB.ListBox ListaDistribuicao 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2865
            Left            =   -74730
            TabIndex        =   177
            Top             =   1110
            Width           =   10485
         End
         Begin VB.Frame FraFiscaisPrincipal 
            Caption         =   "FraFiscaisPrincipal"
            Height          =   3800
            Left            =   -74850
            TabIndex        =   56
            Top             =   750
            Width           =   10500
            Begin VB.Frame FraFiscais 
               Caption         =   "FraFiscais"
               Height          =   2800
               Left            =   100
               TabIndex        =   57
               Top             =   120
               Width           =   10300
               Begin VB.CommandButton CmdFiscaisFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":37D9A
                  Style           =   1  'Graphical
                  TabIndex        =   78
                  Top             =   600
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":38664
                  Style           =   1  'Graphical
                  TabIndex        =   79
                  Top             =   900
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":38F2E
                  Style           =   1  'Graphical
                  TabIndex        =   80
                  Top             =   1200
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":397F8
                  Style           =   1  'Graphical
                  TabIndex        =   81
                  Top             =   1500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.HScrollBar ScrollFiscais 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   61
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
               Begin VB.Frame FraFiscaisBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   58
                  Top             =   2300
                  Width           =   950
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   55
                     Left            =   0
                     TabIndex        =   143
                     Top             =   5800
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaEcf.frx":3A0C2
                  End
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   60
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaEcf.frx":3A3DC
                  End
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   59
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaEcf.frx":3A536
                  End
               End
               Begin VB.Frame FraFiscaisBase 
                  Caption         =   "FraFiscaisBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   62
                  Top             =   150
                  Width           =   9600
                  Begin VB.Frame FraFiscaisDados 
                     Caption         =   "                                                                                                       FraFiscaisDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   65
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   10
                        Left            =   3000
                        TabIndex        =   76
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2670
                        TabIndex        =   75
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2070
                        TabIndex        =   73
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   2340
                        TabIndex        =   74
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   60
                        TabIndex        =   66
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   900
                        TabIndex        =   69
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1200
                        TabIndex        =   70
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   360
                        TabIndex        =   67
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   630
                        TabIndex        =   68
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1500
                        TabIndex        =   71
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   1770
                        TabIndex        =   72
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   11
                        Left            =   3330
                        TabIndex        =   77
                        Top             =   0
                        Width           =   315
                     End
                  End
                  Begin VB.Frame FraFiscaisNavega 
                     Caption         =   "FraFiscaisNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   63
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridFiscais 
                        Bindings        =   "FrmVendaEcf.frx":3A850
                        Height          =   1420
                        Left            =   60
                        TabIndex        =   64
                        Top             =   250
                        Width           =   13200
                        _ExtentX        =   23283
                        _ExtentY        =   2514
                        _Version        =   393216
                        AllowUpdate     =   0   'False
                        BackColor       =   -2147483633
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
                        ColumnCount     =   12
                        BeginProperty Column00 
                           DataField       =   "TIPOMOVIMENTO"
                           Caption         =   "TpMov"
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
                           DataField       =   "CFOP"
                           Caption         =   "CFOP"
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
                           DataField       =   "ALIQUOTA"
                           Caption         =   "Aliquota"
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
                           DataField       =   "DECRETO"
                           Caption         =   "Depto"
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
                        BeginProperty Column04 
                           DataField       =   "ICMSBASE"
                           Caption         =   "ICMS-Base"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column05 
                           DataField       =   "ICMSST"
                           Caption         =   "ICMS-S.TRIB"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column06 
                           DataField       =   "ICMSISENTO"
                           Caption         =   "ICMS-Isento"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column07 
                           DataField       =   "ICMSOUTRAS"
                           Caption         =   "ICMS-Outras"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column08 
                           DataField       =   "IPIBASE"
                           Caption         =   "IPI-Base"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column09 
                           DataField       =   "IPIISENTO"
                           Caption         =   "IPI-Isento"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column10 
                           DataField       =   "IPIOUTRAS"
                           Caption         =   "IPI-Outras"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column11 
                           DataField       =   "IPICREDITO"
                           Caption         =   "IPI-Crédito"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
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
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   645,165
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                        EndProperty
                     End
                  End
               End
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   2
               Left            =   9900
               TabIndex        =   152
               ToolTipText     =   "EFETIVAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":3A86A
            End
            Begin Threed.SSCommand CmdCalcular 
               Height          =   540
               Index           =   2
               Left            =   9300
               TabIndex        =   151
               ToolTipText     =   "CALCULAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":3B144
            End
            Begin VB.Label LblNavegacao 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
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
               Index           =   2
               Left            =   0
               TabIndex        =   153
               Top             =   3550
               Width           =   10500
            End
         End
         Begin VB.Frame FraProdPrincipal 
            Caption         =   "FraProdPrincipal"
            Height          =   3800
            Left            =   150
            TabIndex        =   92
            Top             =   750
            Width           =   10500
            Begin VB.Frame FraProd 
               Caption         =   "FraProd"
               Height          =   2800
               Left            =   100
               TabIndex        =   93
               Top             =   120
               Width           =   10300
               Begin VB.HScrollBar ScrollProd 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   97
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
               Begin VB.Frame FraProdBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   94
                  Top             =   2300
                  Width           =   950
                  Begin Threed.SSCommand CmdProd 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   95
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaEcf.frx":3BA1E
                  End
                  Begin Threed.SSCommand CmdProd 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   96
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaEcf.frx":3BD38
                  End
                  Begin Threed.SSCommand CmdProd 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   211
                     ToolTipText     =   "COMPOSIÇÃO DO PRODUTO"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     ForeColor       =   255
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Small Fonts"
                        Size            =   6
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   1
                     Picture         =   "FrmVendaEcf.frx":3BE92
                  End
               End
               Begin VB.Frame FraProdBase 
                  Caption         =   "FraProdBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   98
                  Top             =   150
                  Width           =   9600
                  Begin VB.Frame FraProdNavega 
                     Caption         =   "FraProdNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   99
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridProd 
                        Bindings        =   "FrmVendaEcf.frx":3C42C
                        Height          =   1420
                        Left            =   60
                        TabIndex        =   100
                        Top             =   250
                        Width           =   13200
                        _ExtentX        =   23283
                        _ExtentY        =   2514
                        _Version        =   393216
                        AllowUpdate     =   0   'False
                        BackColor       =   -2147483633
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
                        ColumnCount     =   6
                        BeginProperty Column00 
                           DataField       =   "Produto"
                           Caption         =   "Código"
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
                           DataField       =   "Un"
                           Caption         =   "Un"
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
                           DataField       =   "Quantidade"
                           Caption         =   "Quantidade"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column04 
                           DataField       =   "Unitario"
                           Caption         =   "Unitario"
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
                           DataField       =   "Total"
                           Caption         =   "Total"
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
                        SplitCount      =   1
                        BeginProperty Split0 
                           ScrollBars      =   0
                           BeginProperty Column00 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4500,284
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   345,26
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   959,811
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1244,976
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraProdDados 
                     Caption         =   "                                                                                           FraProdDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   101
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridProd 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1785
                        TabIndex        =   107
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProd 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   106
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProd 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1215
                        TabIndex        =   105
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProd 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        Locked          =   -1  'True
                        TabIndex        =   104
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProd 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   645
                        Locked          =   -1  'True
                        TabIndex        =   103
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProd 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   102
                        Top             =   0
                        Width           =   280
                     End
                  End
               End
               Begin VB.CommandButton CmdProdFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":3C444
                  Style           =   1  'Graphical
                  TabIndex        =   108
                  Top             =   600
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":3CD0E
                  Style           =   1  'Graphical
                  TabIndex        =   109
                  Top             =   900
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":3D5D8
                  Style           =   1  'Graphical
                  TabIndex        =   110
                  Top             =   1200
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":3DEA2
                  Style           =   1  'Graphical
                  TabIndex        =   111
                  Top             =   1500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   4
               Left            =   9900
               TabIndex        =   164
               ToolTipText     =   "EFETIVAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":3E76C
            End
            Begin Threed.SSCommand CmdCalcular 
               Height          =   540
               Index           =   4
               Left            =   9300
               TabIndex        =   165
               ToolTipText     =   "CALCULAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":3F046
            End
            Begin VB.Label LblNavegacao 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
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
               Index           =   4
               Left            =   0
               TabIndex        =   166
               Top             =   3550
               Width           =   10500
            End
         End
         Begin Threed.SSFrame FraObservacaoTab 
            DragMode        =   1  'Automatic
            Height          =   3795
            Left            =   -74850
            TabIndex        =   82
            Top             =   750
            Width           =   10500
            _Version        =   65536
            _ExtentX        =   18521
            _ExtentY        =   6703
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.Frame Frame2 
               Height          =   1635
               Left            =   8610
               TabIndex        =   85
               Top             =   180
               Width           =   1725
               Begin VB.TextBox TxtConferidoOk 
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
                  Left            =   1305
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   87
                  Top             =   210
                  Width           =   270
               End
               Begin VB.TextBox TxtCanceladoOk 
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
                  ForeColor       =   &H000000C0&
                  Height          =   360
                  Left            =   1305
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   91
                  Top             =   1140
                  Width           =   290
               End
               Begin VB.TextBox TxtGemsOk 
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
                  Left            =   1300
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   89
                  Top             =   645
                  Width           =   270
               End
               Begin VB.Label Label1 
                  AutoSize        =   -1  'True
                  Caption         =   "CONFERIDO :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   86
                  Top             =   210
                  Width           =   960
               End
               Begin VB.Label Label13 
                  AutoSize        =   -1  'True
                  Caption         =   "CANCELADA  :"
                  ForeColor       =   &H00000080&
                  Height          =   210
                  Left            =   150
                  TabIndex        =   90
                  Top             =   1140
                  Width           =   1095
               End
               Begin VB.Label Label10 
                  AutoSize        =   -1  'True
                  Caption         =   "GEMS OK :"
                  Height          =   210
                  Left            =   150
                  TabIndex        =   88
                  Top             =   630
                  Width           =   795
               End
            End
            Begin VB.TextBox TxtObservacao 
               Height          =   870
               Left            =   330
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   84
               Top             =   630
               Width           =   7335
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   3
               Left            =   9900
               TabIndex        =   155
               ToolTipText     =   "EFETIVAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":3F920
            End
            Begin Threed.SSCommand CmdCalcular 
               Height          =   540
               Index           =   3
               Left            =   9300
               TabIndex        =   154
               ToolTipText     =   "CALCULAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":401FA
            End
            Begin VB.Label LblObservacao 
               AutoSize        =   -1  'True
               Caption         =   "&Observação :"
               Height          =   210
               Left            =   330
               TabIndex        =   83
               Top             =   360
               Width           =   990
            End
            Begin VB.Label LblNavegacao 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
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
               Index           =   3
               Left            =   0
               TabIndex        =   156
               Top             =   3550
               Width           =   10500
            End
         End
         Begin VB.Frame FraProdutoTab 
            Caption         =   "FraProdutoTab"
            Height          =   3800
            Left            =   -74850
            TabIndex        =   31
            Top             =   750
            Width           =   10500
            Begin VB.Frame FraProduto 
               Caption         =   "FraProduto"
               Height          =   2800
               Left            =   100
               TabIndex        =   32
               Top             =   120
               Width           =   10300
               Begin VB.CommandButton CmdProdutoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":40AD4
                  Style           =   1  'Graphical
                  TabIndex        =   55
                  Top             =   1500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":4139E
                  Style           =   1  'Graphical
                  TabIndex        =   54
                  Top             =   1200
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":41C68
                  Style           =   1  'Graphical
                  TabIndex        =   53
                  Top             =   900
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmVendaEcf.frx":42532
                  Style           =   1  'Graphical
                  TabIndex        =   52
                  Top             =   600
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Frame FraProdutoBase 
                  Caption         =   "FraProdutoBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   37
                  Top             =   150
                  Width           =   9600
                  Begin VB.Frame FraProdutoDados 
                     Caption         =   "                                                                                                        FraProdutoDados"
                     Height          =   465
                     Left            =   240
                     TabIndex        =   40
                     Top             =   1500
                     Width           =   17300
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   10
                        Left            =   2940
                        TabIndex        =   51
                        Top             =   0
                        Visible         =   0   'False
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   600
                        Locked          =   -1  'True
                        MaxLength       =   2
                        TabIndex        =   43
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   320
                        Locked          =   -1  'True
                        MaxLength       =   40
                        TabIndex        =   42
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2640
                        TabIndex        =   50
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   2340
                        TabIndex        =   49
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2040
                        TabIndex        =   48
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   1740
                        TabIndex        =   47
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1470
                        TabIndex        =   46
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1200
                        TabIndex        =   45
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   880
                        TabIndex        =   44
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   30
                        TabIndex        =   41
                        Top             =   0
                        Width           =   280
                     End
                  End
                  Begin VB.Frame FraProdutoNavega 
                     Caption         =   "FraProdutoNavega"
                     Height          =   1245
                     Left            =   150
                     TabIndex        =   38
                     Top             =   150
                     Width           =   15000
                     Begin MSDataGridLib.DataGrid DBGridProduto 
                        Bindings        =   "FrmVendaEcf.frx":42DFC
                        Height          =   1266
                        Left            =   60
                        TabIndex        =   39
                        Top             =   250
                        Width           =   18000
                        _ExtentX        =   31750
                        _ExtentY        =   2223
                        _Version        =   393216
                        AllowUpdate     =   0   'False
                        BackColor       =   -2147483633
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
                        ColumnCount     =   11
                        BeginProperty Column00 
                           DataField       =   "PRODUTO"
                           Caption         =   "Código"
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
                           DataField       =   "NOME"
                           Caption         =   "Decreto-Nome"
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
                           DataField       =   "UNIDADE"
                           Caption         =   "Un"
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
                           DataField       =   "QUANTIDADE"
                           Caption         =   "Quantidade"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column04 
                           DataField       =   "UNITARIO"
                           Caption         =   "Unitário"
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
                           DataField       =   "TOTAL"
                           Caption         =   "Total"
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
                           DataField       =   "ICMS"
                           Caption         =   "% Icms"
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
                        BeginProperty Column07 
                           DataField       =   "DESCONTO"
                           Caption         =   "Vr.Desc.Total"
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
                        BeginProperty Column08 
                           DataField       =   "BASEICMS"
                           Caption         =   "Base Icms"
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
                        BeginProperty Column09 
                           DataField       =   "REDUCAO"
                           Caption         =   "Red.ICMS"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column10 
                           DataField       =   "CUSTO"
                           Caption         =   "Custo"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,0000"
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
                              ColumnWidth     =   1005,165
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   4500,284
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   345,26
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   959,811
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   569,764
                           EndProperty
                           BeginProperty Column07 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   929,764
                           EndProperty
                           BeginProperty Column08 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column09 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   959,811
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraProdutoBotao 
                  Height          =   435
                  Left            =   1000
                  TabIndex        =   33
                  Top             =   2300
                  Width           =   915
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   34
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaEcf.frx":42E16
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   35
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmVendaEcf.frx":43130
                  End
               End
               Begin VB.HScrollBar ScrollProduto 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   36
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   1
               Left            =   9900
               TabIndex        =   149
               ToolTipText     =   "EFETIVAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":4328A
            End
            Begin Threed.SSCommand CmdCalcular 
               Height          =   540
               Index           =   1
               Left            =   9300
               TabIndex        =   148
               ToolTipText     =   "CALCULAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":43B64
            End
            Begin VB.Label LblNavegacao 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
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
               Index           =   1
               Left            =   0
               TabIndex        =   150
               Top             =   3550
               Width           =   10500
            End
         End
         Begin VB.Frame FraCadastroTab 
            Height          =   3800
            Left            =   -74850
            TabIndex        =   3
            Top             =   780
            Width           =   10500
            Begin VB.TextBox TxtRegFiscal 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5200
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   21
               Top             =   1250
               Width           =   1500
            End
            Begin VB.TextBox TxtDescontoRateio 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1150
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   113
               Top             =   1600
               Width           =   1500
            End
            Begin VB.TextBox TxtAssociado 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5200
               MaxLength       =   4
               TabIndex        =   12
               Top             =   550
               Width           =   700
            End
            Begin VB.TextBox TxtComissao 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   6600
               MaxLength       =   16
               TabIndex        =   30
               ToolTipText     =   "Informe zero para Sair na NF volumes de acordo com o cadastro de produtos"
               Top             =   3150
               Width           =   1000
            End
            Begin VB.TextBox TxtValorGlobal 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8900
               MaxLength       =   16
               TabIndex        =   202
               Top             =   2650
               Width           =   1500
            End
            Begin VB.TextBox TxtGerencialOk 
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
               ForeColor       =   &H000000C0&
               Height          =   360
               Left            =   8900
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   204
               Top             =   1560
               Visible         =   0   'False
               Width           =   290
            End
            Begin VB.TextBox TxtFinal 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6660
               MaxLength       =   6
               TabIndex        =   19
               Top             =   900
               Width           =   1100
            End
            Begin VB.TextBox TxtInicial 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5200
               MaxLength       =   6
               TabIndex        =   17
               Top             =   900
               Width           =   1100
            End
            Begin VB.TextBox TxtCancelado 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1150
               MaxLength       =   16
               TabIndex        =   115
               Top             =   1950
               Width           =   1500
            End
            Begin VB.TextBox TxtIcmsST 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   6100
               MaxLength       =   16
               TabIndex        =   125
               Top             =   2300
               Width           =   1500
            End
            Begin VB.TextBox TxtBaseIcmsSt 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   3600
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   123
               Top             =   2300
               Width           =   1500
            End
            Begin VB.TextBox TxtEcf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1150
               MaxLength       =   2
               TabIndex        =   15
               Top             =   900
               Width           =   630
            End
            Begin VB.TextBox TxtCfop 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6990
               MaxLength       =   4
               TabIndex        =   26
               Top             =   2650
               Width           =   600
            End
            Begin VB.TextBox TxtTipoMovimento 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1150
               MaxLength       =   3
               TabIndex        =   23
               Top             =   2650
               Width           =   580
            End
            Begin VB.TextBox TxtValorContabil 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8900
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   127
               Top             =   1950
               Width           =   1500
            End
            Begin VB.TextBox TxtIcms 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   6100
               MaxLength       =   16
               TabIndex        =   121
               Top             =   1950
               Width           =   1500
            End
            Begin VB.TextBox TxtDesconto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1150
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   117
               Top             =   2300
               Width           =   1500
            End
            Begin VB.TextBox TxtBaseIcms 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   3600
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   119
               Top             =   1950
               Width           =   1500
            End
            Begin VB.TextBox TxtValorTotal 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8900
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   129
               Top             =   2300
               Width           =   1500
            End
            Begin VB.TextBox TxtUsuarioCadastro 
               BackColor       =   &H8000000F&
               ForeColor       =   &H00000080&
               Height          =   315
               Left            =   1830
               Locked          =   -1  'True
               MaxLength       =   30
               TabIndex        =   28
               Top             =   3150
               Width           =   3600
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2600
               MaxLength       =   10
               TabIndex        =   7
               Top             =   200
               Width           =   1200
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5200
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   9
               Top             =   200
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1150
               MaxLength       =   8
               TabIndex        =   5
               Top             =   200
               Width           =   850
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   0
               Left            =   9900
               TabIndex        =   146
               ToolTipText     =   "EFETIVAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":4443E
            End
            Begin Threed.SSCommand CmdCalcular 
               Height          =   540
               Index           =   0
               Left            =   9300
               TabIndex        =   145
               ToolTipText     =   "CALCULAR"
               Top             =   3000
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":44D18
            End
            Begin Threed.SSCommand CmdGerencial 
               Height          =   1035
               Left            =   9420
               TabIndex        =   205
               ToolTipText     =   "Transformar em Gerêncial"
               Top             =   930
               Width           =   975
               _Version        =   65536
               _ExtentX        =   1720
               _ExtentY        =   1826
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmVendaEcf.frx":455F2
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "&Reg.Fiscal :"
               Height          =   210
               Left            =   4305
               TabIndex        =   20
               Top             =   1290
               Width           =   840
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               Caption         =   "&Gerencial :"
               Height          =   210
               Left            =   7950
               TabIndex        =   212
               Top             =   1600
               Width           =   780
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "&Desc.Rateio:"
               Height          =   210
               Left            =   100
               TabIndex        =   112
               Top             =   1600
               Width           =   915
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "&Associado :"
               Height          =   210
               Left            =   4305
               TabIndex        =   11
               Top             =   550
               Width           =   870
            End
            Begin VB.Label LblAssociadoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   5920
               TabIndex        =   13
               Top             =   550
               Width           =   4450
            End
            Begin VB.Label LblComissao 
               AutoSize        =   -1  'True
               Caption         =   "&Comissão :"
               Height          =   210
               Left            =   5670
               TabIndex        =   29
               Top             =   3150
               Width           =   795
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "&Global :"
               Height          =   210
               Left            =   7950
               TabIndex        =   203
               Top             =   2650
               Width           =   540
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "A"
               Height          =   210
               Left            =   6450
               TabIndex        =   18
               Top             =   900
               Width           =   120
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Cupom :"
               Height          =   210
               Left            =   4300
               TabIndex        =   16
               Top             =   900
               Width           =   585
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "&Cancelado:"
               Height          =   210
               Left            =   100
               TabIndex        =   114
               Top             =   1950
               Width           =   810
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "&Vr. ICMS-ST:"
               Height          =   210
               Left            =   5145
               TabIndex        =   124
               Top             =   2300
               Width           =   930
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Base ST :"
               Height          =   210
               Left            =   2745
               TabIndex        =   122
               Top             =   2300
               Width           =   705
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "&Num.da ECF :"
               Height          =   210
               Left            =   100
               TabIndex        =   14
               Top             =   900
               Width           =   960
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&CFOP :"
               Height          =   210
               Index           =   2
               Left            =   6390
               TabIndex        =   25
               Top             =   2655
               Width           =   495
            End
            Begin VB.Label LblTipoMovimento 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo Movto :"
               Height          =   210
               Left            =   100
               TabIndex        =   22
               Top             =   2650
               Width           =   870
            End
            Begin VB.Label LblTipoMovimentoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   1755
               TabIndex        =   24
               Top             =   2650
               Width           =   4545
            End
            Begin VB.Label LblIcms 
               AutoSize        =   -1  'True
               Caption         =   "&Vr. ICMS:"
               Height          =   210
               Left            =   5145
               TabIndex        =   120
               Top             =   1950
               Width           =   675
            End
            Begin VB.Label LblDesconto 
               AutoSize        =   -1  'True
               Caption         =   "&Desc.Mercad:"
               Height          =   210
               Left            =   100
               TabIndex        =   116
               Top             =   2300
               Width           =   1005
            End
            Begin VB.Label LblBaseIcms 
               AutoSize        =   -1  'True
               Caption         =   "&Base ICMS:"
               Height          =   210
               Left            =   2745
               TabIndex        =   118
               Top             =   1950
               Width           =   825
            End
            Begin VB.Label LblValorContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Contábil :"
               Height          =   210
               Left            =   7950
               TabIndex        =   126
               Top             =   1950
               Width           =   885
            End
            Begin VB.Label LblValorTotal 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Total :"
               Height          =   210
               Left            =   7950
               TabIndex        =   128
               Top             =   2300
               Width           =   660
            End
            Begin VB.Label LblUsuarioCadastro 
               AutoSize        =   -1  'True
               Caption         =   "Usuário :"
               Height          =   210
               Left            =   100
               TabIndex        =   27
               Top             =   3195
               Width           =   645
            End
            Begin VB.Label LblData 
               AutoSize        =   -1  'True
               Caption         =   "&Data :"
               Height          =   210
               Left            =   2100
               TabIndex        =   6
               Top             =   200
               Width           =   420
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   5625
               TabIndex        =   10
               Top             =   200
               Width           =   4755
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Left            =   4300
               TabIndex        =   8
               Top             =   200
               Width           =   720
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Left            =   100
               TabIndex        =   4
               Top             =   200
               Width           =   690
            End
            Begin VB.Label LblNavegacao 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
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
               Index           =   0
               Left            =   0
               TabIndex        =   147
               Top             =   3550
               Width           =   10500
            End
         End
         Begin Threed.SSFrame SSFrame5 
            Height          =   3800
            Left            =   -74880
            TabIndex        =   138
            Top             =   800
            Width           =   10500
            _Version        =   65536
            _ExtentX        =   18521
            _ExtentY        =   6703
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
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
               Index           =   4000
               Left            =   0
               TabIndex        =   139
               Top             =   3550
               Width           =   10500
            End
         End
         Begin VB.Label Label4 
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " Código     Nome                                                     Un  Quantidade  Unit. Total"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   -74760
            TabIndex        =   178
            Top             =   870
            Width           =   10515
         End
         Begin VB.Label LblBloqueio 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "TODOS OS ACESSOS E ALTERAÇÕES DESTE REGISTRO ESTÃO BLOQUEADOS-NÃO ACEITARÁ MANUTENÇÃO"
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
            Height          =   285
            Left            =   -74850
            TabIndex        =   2
            Top             =   510
            Width           =   10500
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   140
         Top             =   5300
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
         Left            =   300
         TabIndex        =   141
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaEcf.frx":47090
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   660
         TabIndex        =   130
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaEcf.frx":477E2
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   1020
         TabIndex        =   131
         Top             =   5400
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4080
         TabIndex        =   132
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaEcf.frx":47F34
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4440
         TabIndex        =   133
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaEcf.frx":48686
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4800
         TabIndex        =   134
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmVendaEcf.frx":48DD8
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   7500
         TabIndex        =   135
         Top             =   5520
         Width           =   900
      End
      Begin VB.OptionButton OptEcf 
         Caption         =   "Ecf"
         Height          =   195
         Left            =   8520
         TabIndex        =   136
         Top             =   5520
         Width           =   750
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   120
         Top             =   4860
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
         Left            =   630
         Top             =   4710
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
               Picture         =   "FrmVendaEcf.frx":49372
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4968E
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":499AA
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":49CC6
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4A5A2
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4A8BE
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4AD12
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4B166
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4B482
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4B79C
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4BAB6
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4BDD0
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4C0EA
               Key             =   ""
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4C404
               Key             =   ""
            EndProperty
            BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaEcf.frx":4F0DE
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdConferidoGeral 
         Height          =   360
         Left            =   5490
         TabIndex        =   144
         ToolTipText     =   "Calcular e Conferir Automaticamente"
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmVendaEcf.frx":4F238
      End
      Begin VB.OptionButton OptData 
         Caption         =   "Data/Ecf"
         Height          =   195
         Left            =   9270
         TabIndex        =   137
         Top             =   5520
         Width           =   1200
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   142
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
         NumButtons      =   17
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
            Key             =   "CmdEfetivar"
            Object.ToolTipText     =   "Efetivar e Desefetivar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importar das Ecfs"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdEcf"
            Object.ToolTipText     =   "ECF-Emissor de Cupom Fiscal"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdDistribuicao"
            Object.ToolTipText     =   "Distribuição de Produtos"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAnalisar"
            Object.ToolTipText     =   "Analisar diferença de Valores "
            ImageIndex      =   15
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmVendaEcf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Dba As Boolean
Dim Fisco As Boolean
Dim ImportarOk As Boolean
Dim LstData As String
Dim Observacao As String
Dim Opcao As String
Dim OrgaoPublico As Boolean
Dim Registro As String
Dim TabelaCriada As Boolean
Dim TblVendaEcf As Recordset
Dim TblVendaEcfAux As Recordset
Dim UF As String
Dim UnitarioOld As Double
'*********************************************************************************************************************************
'************************************************** GRID *************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridProduto As Recordset
Attribute TblGridProduto.VB_VarHelpID = -1
Dim WithEvents TblGridFiscais As Recordset
Attribute TblGridFiscais.VB_VarHelpID = -1
Dim WithEvents TblGridVendaEcfProd As Recordset
Attribute TblGridVendaEcfProd.VB_VarHelpID = -1
'*********************************************************************************************************************************
Dim Totalizador02(99) As Double   ' 2,16%
Dim Totalizador03(99) As Double   ' 3,10%
Dim Totalizador07(99) As Double
Dim Totalizador08(99) As Double   ' 8,40%
Dim Totalizador12(99) As Double
Dim Totalizador18(99) As Double
Dim Totalizador25(99) As Double
Dim TotalizadorIsentas(99) As Double
Dim TotalizadorOutras(99) As Double
Dim TotalizadorSubstituicao(99) As Double
Dim TotalizadorNaoTributados(99) As Double
Dim TotalizadorDescontos(99) As Double
Dim TotalizadorDescontosRat(99) As Double
Dim TotalizadorCancelamentos(99) As Double
Dim TotalizadorAcrescimos(99) As Double
Dim TotalizadorServicos(99) As Double
'*********************************************************************************************************************************
Dim AjustarSubItem As Boolean
Dim EmpresaTipo As String
Dim EmpresaAliquota As Single
Dim AliquotaPadrao As Double
Dim VerificacaoContabil As Boolean
'*********************************************************************************************************************************
Dim Wz As String
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Arq = "C:\Linner\ImpEcf.Wor"
    If ArquivExiste(Arq) Then Kill Arq
    Arq = "C:\Linner\ImpEcf.Txt"
    If ArquivExiste(Arq) Then Kill Arq
    Open "C:\Linner\ImpEcf.Wor" For Output As #1
    Print #1, TblWorkEmp("Empresa")
    Print #1, Format(TblWorkEmp("Data"), "DDMMYY")
    Close #1
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(Usuariooracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Fisco = False
    Dba = False
    CmdGerencial.Visible = False
    If InStr(Nome, "(ADM)") <> 0 Then Fisco = True
    If InStr(Nome, "(CX)") <> 0 Then Fisco = True
    If InStr(Nome, "(DBA)") <> 0 Then Dba = True: Fisco = True: CmdGerencial.Visible = True
    If InStr(Nome, "(FISCO)") <> 0 Then Fisco = True
    CmdConferidoGeral.Visible = False
    '****************************************************************************************************************************
    '********************************************* EPP E MICROEMPRESA ***********************************************************
    '****************************************************************************************************************************
    SQL = "SELECT AliquotaPadrao FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    AliquotaPadrao = TblCons("AliquotaPadrao")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Table_Name,Owner FROM Dba_Tables WHERE  Table_Name = " + AspTip + UCase("VendaEcfItemTmp") + AspTip + " AND OWNER = '" + CaminhoOracle + "'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CriarOk = True
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("Owner") = CaminhoOracle Then
                CriarOk = False
            Else
                SQL = "DROP TABLE " + TblCons("Owner") + "." + UCase("VendaEcfItemTmp")
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    If CriarOk = True Then
        SQL = "CREATE GLOBAL TEMPORARY TABLE " + CaminhoOracle + "." + UCase("VendaEcfItemTmp") + " ON COMMIT PRESERVE ROWS AS SELECT * FROM  VendaEcfItem WHERE Registro = 'A'"
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE PUBLIC SYNONYM " + UCase("VendaEcfItemTmp") + " FOR " + CaminhoOracle + "." + UCase("VendaEcfItemTmp")
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE INDEX IX_" + UCase("VendaEcfItemTmp") + " ON " + UCase("VendaEcfItemTmp") + " (" + DBGridProduto.Columns(0).Caption + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Table_Name,Owner FROM Dba_Tables WHERE  Table_Name = " + AspTip + UCase("VendaEcfFiscaisTmp") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CriarOk = True
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("Owner") = CaminhoOracle Then
                CriarOk = False
            Else
                SQL = "DROP TABLE " + TblCons("Owner") + "." + UCase("VendaEcfFiscaisTmp")
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    If CriarOk = True Then
        SQL = "CREATE GLOBAL TEMPORARY TABLE " + CaminhoOracle + "." + UCase("VendaEcfFiscaisTmp") + " ON COMMIT PRESERVE ROWS AS SELECT * FROM  VendaEcfFiscais WHERE Registro = 'A'"
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE PUBLIC SYNONYM " + UCase("VendaEcfFiscaisTmp") + " FOR " + CaminhoOracle + "." + UCase("VendaEcfFiscaisTmp")
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE INDEX IX_" + UCase("VendaEcfFiscaisTmp") + " ON " + UCase("VendaEcfFiscaisTmp") + " (" + DBGridFiscais.Columns(0).Caption + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* PROD *************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Table_Name ,Owner FROM Dba_Tables WHERE  Table_Name= " + AspTip + UCase("VendaEcfProdTmp") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CriarOk = True
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("Owner") = CaminhoOracle Then
                CriarOk = False
            Else
                SQL = "DROP TABLE " + TblCons("Owner") + "." + UCase("VendaEcfProdTmp")
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    If CriarOk = True Then
        SQL = "CREATE GLOBAL TEMPORARY TABLE " + CaminhoOracle + "." + UCase("VendaEcfProdTmp") + " ON COMMIT PRESERVE ROWS AS SELECT * FROM  VendaEcfProd WHERE Registro = 'A'"
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE PUBLIC SYNONYM " + UCase("VendaEcfProdTmp") + " FOR " + CaminhoOracle + "." + UCase("VendaEcfProdTmp")
        AbreTabela.SqlSELECT (SQL)
        SQL = "CREATE INDEX IX_" + UCase("VendaEcfProdTmp") + " ON " + UCase("VendaEcfProdTmp") + " (Produto)"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    Set TblGridProduto = New Recordset
    Set TblGridFiscais = New Recordset
    Set TblGridVendaEcfProd = New Recordset
    '****************************************************************************************************************************
    SQL = "SELECT Cep.Uf AS UF FROM CadEmpresa,Cep WHERE CadEmpresa.Cep = Cep.Codigo AND CadEmpresa.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    UF = TblCons("UF")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    PosicionarGrid
    DoEvents
    Ativa_Botao
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    FraEcf.Top = 900
    FraEcf.Left = 400
    FraImportar.Top = 180
    FraImportar.Left = 120
    FraDistribuicao.Top = 180
    FraDistribuicao.Left = 120
    FraDistribuicao.Visible = False
    LblDistribuicao.Visible = False
    CmdDistrOk.Visible = False
    FraAnalise.Top = 0
    FraAnalise.Left = 60
    TabNavegacao.Left = 250
    TabNavegacao.Top = 250
    FraEcf.Visible = False
    For A = 0 To 4
        LblNavegacao(A).Visible = True
    Next A
    FraAnalise.Visible = False
    Me.Show
    '****************************************************************************************************************************
    VerificacaoContabil = False
    If Transfer = "CONTABIL" Or Transfer = "PAGARAUTOK" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&OK"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
        TlbOpcoes.Visible = False
        VerificacaoContabil = True
        Exit Sub
    End If
    '****************************************************************************************************************************
    VerificaDiferenca
    '****************************************************************************************************************************
    SQL = "SELECT Tipo,AliquotaPadrao FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmpresaTipo = TblCons("Tipo")
    EmpresaAliquota = MVal(TblCons("AliquotaPadrao"))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If UCase(Transfer) = UCase("FrmVendaOrc") Then
        '************************************************************************************************************************
        AjustarCalculos
        '************************************************************************************************************************
        Unload Me
        Exit Sub
    End If
    If IntegracaoTerceiros = True Then
      For AA = 0 To 4: CmdCalcular(AA).Visible = False: Next AA
    End If
End Sub
Private Sub VerificaDiferenca()
    SQL = "SELECT COUNT(*) FROM  VendaEcf "
    SQL = SQL + " WHERE"
    SQL = SQL + " ValorContabil + Cancelado <> VALORTOTAL"
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    SQL = SQL + " AND  Data BETWEEN " + DtIni + " AND " + DtFin
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        Ms = "LANÇAMENTO(S) COM DIFERENÇA DE CANCELAMENTO" + Chr(13) + Chr(13)
        '************************************************************************************************************************
        SQL = "SELECT Registro FROM  VendaEcf "
        SQL = SQL + " WHERE"
        SQL = SQL + " ValorContabil + Cancelado <> VALORTOTAL"
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        '************************************************************************************************************************
        MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara: DtIni = MascRetSql
        MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
        '************************************************************************************************************************
        SQL = SQL + " AND  Data BETWEEN " + DtIni + " AND " + DtFin
        SQL = SQL + " ORDER BY Registro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        A = 0
        While Not (TblCons.EOF)
            Ms = Ms + TblCons("Registro") + "   "
            A = A + 1
            If A = 5 Then
                A = 0
                Ms = Ms + Chr(13)
            End If
            TblCons.MoveNext
        Wend
        '************************************************************************************************************************
        MsgBox UCase(Ms), vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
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
    If VerificacaoContabil = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* FISCAIS 5 ********************************************************************
    '****************************************************************************************************************************
    FraDistribuicao.Visible = False
    LblDistribuicao.Visible = False
    CmdDistrOk.Visible = False
    TabNavegacao.Visible = True
    '****************************************************************************************************************************
    If TblWorkEmp("Empresa") > "50" Then
        FraFiscaisPrincipal.Visible = False
    End If
    Limpa_Campos
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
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
    TlbOpcoes.Buttons(14).Visible = False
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
    TlbOpcoes.Buttons(14).Enabled = True
    TlbOpcoes.Buttons(15).Enabled = True
    TlbOpcoes.Buttons(17).Enabled = True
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
    OptEcf.Visible = False
    OptData.Visible = False
    CmdConferidoGeral.Visible = False
    Desativa_Campos
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    For A = 0 To 4
        CmdOkEfetivar(A).Visible = False
        CmdCalcular(A).Visible = False
    Next A
    '****************************************************************************************************************************
    '********************************************* BOTOES ***********************************************************************
    '****************************************************************************************************************************
    Dim Botao(20)
    Dim BotaoMax
    Botao(1) = "Inclusão"
    Botao(2) = "Exclusão"
    Botao(3) = "Alteração"
    Botao(4) = "Verificar"
    Botao(5) = "Consultar"
    Botao(6) = "Grid de Consulta"
    Botao(7) = "Listagens"
    Botao(8) = "Efetivações"
    Botao(9) = "Importação"
    Botao(10) = "Ecf"
    Botao(11) = "Distribuição"
    Botao(12) = "Analise Valor"
    '****************************************************************************************************************************
    BotaoMax = "12"
    '****************************************************************************************************************************
    '********************************************* ADICIONAR BOTOES *************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE MnuBotao WHERE Programa= " + AspTip + UCase("VendaEcf") + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao > " + AspTip + BotaoMax + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT DECODE(MAX(Botao),NULL,'01',MAX(Botao)) AS BotaoIni FROM MnuBotao WHERE Programa= " + AspTip + UCase("VendaEcf") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = TblCons("BotaoIni") + 1 To Val(BotaoMax)
        SQL = "INSERT INTO MnuBotao(" + Chr(13)
        SQL = SQL + " Programa , " + Chr(13)
        SQL = SQL + " Botao , " + Chr(13)
        SQL = SQL + " Nome ) " + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        SQL = SQL + AspTip + UCase("VendaEcf") + AspTip + ", " + Chr(13)
        MascTip = "##": MascCpo = A: Mascara
        SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
        SQL = SQL + AspTip + Botao(A) + AspTip + ") "
        AbreTabela.SqlSELECT (SQL)
    Next A
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + UCase("VendaEcf") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(Usuariooracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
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
        If Mid(TblCons("BotaoAcesso"), 11, 1) = "X" Then TlbOpcoes.Buttons(14).Visible = True
        If Mid(TblCons("BotaoAcesso"), 12, 1) = "X" Then TlbOpcoes.Buttons(15).Visible = True
        TlbOpcoes.Buttons(17).Visible = True
    End If
    '****************************************************************************************************************************
    If InStr(UCase(CaminhoSistema), UCase("\Livro")) <> 0 Then
        For A = 1 To 15
            If A = 4 Then A = 5
            TlbOpcoes.Buttons(A).Visible = False
        Next A
    End If
    '****************************************************************************************************************************
    FraAnalise.Visible = False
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
    TlbOpcoes.Buttons(10).Enabled = False
    TlbOpcoes.Buttons(12).Enabled = False
    TlbOpcoes.Buttons(14).Enabled = False
    TlbOpcoes.Buttons(15).Enabled = False
    TlbOpcoes.Buttons(17).Enabled = False
    Ativa_Campos
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    If IntegracaoTerceiros = False Then
        For A = 0 To 4
            CmdOkEfetivar(A).Visible = True
            CmdCalcular(A).Visible = True
        Next A
    Else
        For A = 0 To 4
            CmdOkEfetivar(A).Visible = False
            CmdCalcular(A).Visible = False
        Next A
    End If
    '****************************************************************************************************************************
End Sub
Private Sub Ativa_Campos()
    '****************************************************************************************************************************
    '********************************************* PASTAS ***********************************************************************
    '****************************************************************************************************************************
    Dim Pasta(20)
    Dim PastaOk(20) As Boolean
    Dim PastaMax
    '****************************************************************************************************************************
    Pasta(1) = "Cadastro":            PastaOk(1) = True
    Pasta(2) = "Produtos":            PastaOk(2) = True
    Pasta(3) = "Fiscais":             PastaOk(3) = True
    Pasta(4) = "Observacao":          PastaOk(4) = True
    '****************************************************************************************************************************
    PastaMax = "04"
    '****************************************************************************************************************************
    '********************************************* ADICIONAR PASTAS *************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuPasta WHERE Programa= " + AspTip + UCase("VendaEcf") + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Pasta = " + AspTip + PastaMax + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuPasta WHERE Programa= " + AspTip + UCase("VendaEcf") + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS AS PASTAS" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO VendaEcf ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox UCase(Ms), vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuPasta WHERE Programa= " + AspTip + UCase("VendaEcf") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(PastaMax)
            SQL = "INSERT INTO MnuPasta(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Pasta , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + AspTip + UCase("VendaEcf") + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + AspTip + Pasta(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " PastaAcesso = " + AspTip + Left(String(Val(PastaMax), "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + UCase("VendaEcf") + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT PastaAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + UCase("VendaEcf") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(Usuariooracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(PastaMax)
        If Mid(TblCons("PastaAcesso"), A, 1) <> "X" Then PastaOk(A) = False
    Next A
    '****************************************************************************************************************************
    TxtRegistro.Enabled = True
    If Opcao = "D" Then Exit Sub
    If Opcao = "M" Then
        TxtConferidoOk.Enabled = True
        TxtGemsOk.Enabled = True
        TxtCanceladoOk.Enabled = True
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    If PastaOk(1) = True Then
        TxtData.Enabled = True
        TxtEmpresa.Enabled = True
        TxtUsuarioCadastro.Enabled = True
        TxtEcf.Enabled = True
        TxtInicial.Enabled = True
        TxtFinal.Enabled = True
        TxtRegFiscal.Enabled = True
        TxtIcms.Enabled = True
        TxtCancelado.Enabled = True
        TxtDesconto.Enabled = True
        TxtDescontoRateio.Enabled = True
        TxtBaseIcms.Enabled = True
        TxtBaseIcmsSt.Enabled = True
        TxtIcmsST.Enabled = True
        TxtValorContabil.Enabled = True
        TxtValorTotal.Enabled = True
        TxtAssociado.Enabled = True
        TxtComissao.Enabled = True
        TxtValorGlobal.Enabled = True
        TxtTipoMovimento.Enabled = True
        TxtCfop.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    If PastaOk(2) = True Then
        FraProduto.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* FISCAIS 3 ********************************************************************
    '****************************************************************************************************************************
    If PastaOk(3) = True And TblWorkEmp("Empresa") <= "50" Then
        FraFiscais.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    If PastaOk(4) = True Then
        TxtObservacao.Enabled = True
    End If
    '****************************************************************************************************************************
    FraAnalise.Visible = False
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    TxtData.Enabled = False
    TxtEmpresa.Enabled = False
    TxtEcf.Enabled = False
    TxtInicial.Enabled = False
    TxtFinal.Enabled = False
    TxtRegFiscal.Enabled = False
    TxtUsuarioCadastro.Enabled = False
    TxtIcms.Enabled = False
    TxtCancelado.Enabled = False
    TxtDesconto.Enabled = False
    TxtDescontoRateio.Enabled = False
    TxtBaseIcms.Enabled = False
    TxtBaseIcmsSt.Enabled = False
    TxtIcmsST.Enabled = False
    TxtValorContabil.Enabled = False
    TxtValorTotal.Enabled = False
    TxtAssociado.Enabled = False
    TxtComissao.Enabled = False
    TxtValorGlobal.Enabled = False
    TxtTipoMovimento.Enabled = False
    TxtCfop.Enabled = False
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    FraProduto.Enabled = False
    '****************************************************************************************************************************
    '********************************************* FISCAIS 3 ********************************************************************
    '****************************************************************************************************************************
    FraFiscais.Enabled = False
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    TxtObservacao.Enabled = False
    TxtConferidoOk.Enabled = False
    TxtGerencialOk.Enabled = False
    TxtGemsOk.Enabled = False
    TxtCanceladoOk.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    If TblVendaEcf.BOF Or TblVendaEcf.EOF Then Exit Sub
    Screen.MousePointer = vbHourglass
    SQL = "SELECT * FROM VendaEcf WHERE Registro = " + AspTip + TblVendaEcf("Registro") + AspTip
    Set TblVendaEcfAux = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaEcfAux("BloqueioFinal"))) Then LblBloqueio.Visible = True
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaEcfAux("Registro"))) Then TxtRegistro = TblVendaEcfAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblVendaEcfAux("Data"))) Then TxtData = TblVendaEcfAux("Data") Else TxtData = ""
    If Not (IsNull(TblVendaEcfAux("Empresa"))) Then TxtEmpresa = TblVendaEcfAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblVendaEcfAux("Ecf"))) Then TxtEcf = TblVendaEcfAux("Ecf") Else TxtEcf = ""
    If Not (IsNull(TblVendaEcfAux("Inicial"))) Then TxtInicial = TblVendaEcfAux("Inicial") Else TxtInicial = ""
    If Not (IsNull(TblVendaEcfAux("Final"))) Then TxtFinal = TblVendaEcfAux("Final") Else TxtFinal = ""
    If Not (IsNull(TblVendaEcfAux("RegFiscal"))) Then TxtRegFiscal = TblVendaEcfAux("RegFiscal") Else TxtRegFiscal = ""
    If Not (IsNull(TblVendaEcfAux("UsuarioCadastro"))) Then TxtUsuarioCadastro = TblVendaEcfAux("UsuarioCadastro") Else TxtUsuarioCadastro = ""
    If Not (IsNull(TblVendaEcfAux("Icms"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("Icms"): Mascara: TxtIcms = MascRet
    If Not (IsNull(TblVendaEcfAux("Cancelado"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("Cancelado"): Mascara: TxtCancelado = MascRet
    If Not (IsNull(TblVendaEcfAux("Desconto"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("Desconto"): Mascara: TxtDesconto = MascRet
    If Not (IsNull(TblVendaEcfAux("DescontoRateio"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("DescontoRateio"): Mascara: TxtDescontoRateio = MascRet
    If Not (IsNull(TblVendaEcfAux("BaseIcms"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("BaseIcms"): Mascara: TxtBaseIcms = MascRet
    If Not (IsNull(TblVendaEcfAux("BaseIcmsSt"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("BaseIcmsSt"): Mascara: TxtBaseIcmsSt = MascRet
    If Not (IsNull(TblVendaEcfAux("IcmsSt"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("IcmsSt"): Mascara: TxtIcmsST = MascRet
    If Not (IsNull(TblVendaEcfAux("ValorContabil"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("ValorContabil"): Mascara: TxtValorContabil = MascRet
    If Not (IsNull(TblVendaEcfAux("ValorTotal"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("ValorTotal"): Mascara: TxtValorTotal = MascRet
    If Not (IsNull(TblVendaEcfAux("Associado"))) Then TxtAssociado = TblVendaEcfAux("Associado") Else TxtAssociado = "0000"
    If Not (IsNull(TblVendaEcfAux("Comissao"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("Comissao"): Mascara: TxtComissao = MascRet
    If Not (IsNull(TblVendaEcfAux("ValorGlobal"))) Then MascTip = "999999999999#,##": MascCpo = TblVendaEcfAux("ValorGlobal"): Mascara: TxtValorGlobal = MascRet
    If Not (IsNull(TblVendaEcfAux("TipoMovimento"))) Then TxtTipoMovimento = TblVendaEcfAux("TipoMovimento") Else TxtTipoMovimento = ""
    If Not (IsNull(TblVendaEcfAux("Cfop"))) Then TxtCfop = TblVendaEcfAux("Cfop") Else TxtCfop = ""
    Registro = TxtRegistro
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* FISCAIS 3 ********************************************************************
    '****************************************************************************************************************************
    LblNavegacaoDescricao
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblVendaEcfAux("Observacao"))) Then TxtObservacao = TblVendaEcfAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblVendaEcfAux("ConferidoOk"))) Then TxtConferidoOk = TblVendaEcfAux("ConferidoOk") Else TxtConferidoOk = ""
    If Not (IsNull(TblVendaEcfAux("GerencialOk"))) Then TxtGerencialOk = TblVendaEcfAux("GerencialOk") Else TxtGerencialOk = ""
    If Not (IsNull(TblVendaEcfAux("GemsOK"))) Then TxtGemsOk = TblVendaEcfAux("GemsOK") Else TxtGemsOk = ""
    If Not (IsNull(TblVendaEcfAux("CanceladoOk"))) Then TxtCanceladoOk = TblVendaEcfAux("CanceladoOk") Else TxtCanceladoOk = ""
    '****************************************************************************************************************************
    If Opcao = "A" And MVal(TxtEcf) > 50 Then
        '************************************************************************************************************************
        TxtInicial = "000000"
        TxtFinal = "000000"
        '************************************************************************************************************************
        TxtCancelado = "0,00"
        TxtBaseIcms = "0,00"
        TxtIcms = "0,00"
        TxtValorContabil = "0,00"
        TxtDesconto = "0,00"
        TxtDescontoRateio = "0,00"
        TxtBaseIcmsSt = "0,00"
        TxtIcmsST = "0,00"
        TxtValorTotal = "0,00"
        '************************************************************************************************************************
        TxtGerencialOk = "X"
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    CriarTabelaTmp
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* AJUSTA DECRETO ***************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT ROWID,Produto FROM VendaEcfItemTmp WHERE Decreto IS NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '******************************************************************************************************************
            SQL = " UPDATE VendaEcfItemTmp SET " + Chr(13)
            SQL = SQL + " Decreto = " + MSqlStr(Vinculo_ProdutoDecreto(TblCons("Produto"), TxtData)) + Chr(13)
            SQL = SQL + " WHERE  ROWID = " + MSqlStr(TblCons("ROWID"))
            AbreTabela.SqlSELECT (SQL)
            '******************************************************************************************************************
            Set TblConsTot = Nothing
            TblCons.MoveNext
        Wend
        DisplayProduto
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************

    DisplayProduto
    DisplayFiscais
    DisplayProd
    DisplayDist
    '****************************************************************************************************************************
    DescricaoEmpresa
    DescricaoAssociado
    DescricaoTipomovimento
    DescricaoCfop
    '****************************************************************************************************************************
    Set TblVendaEcfAux = Nothing
1000
    CmdEmissao(1).Enabled = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CriarTabelaTmp()
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaEcfItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* FISCAIS 3 ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfFiscaisTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  VendaEcfFiscaisTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfFiscais " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PROD *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfProdTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaEcfProdTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfProd " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Produto FROM VendaEcfProdTmp GROUP BY Produto HAVING COUNT(*) > 1"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " SUM(Quantidade) AS Quantidade," + Chr(13)
            SQL = SQL + " SUM(Total) AS Total" + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcfProdTmp " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsTot = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ROWID" + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcfProdTmp " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto"))
            Set TblConsDup = AbreTabela.SqlSELECT(SQL)
            TblConsDup.MoveFirst
            TblConsDup.MoveNext
            While Not (TblConsDup.EOF)
                SQL = "DELETE VendaEcfProdTmp WHERE ROWID = " + MSqlStr(TblConsDup("ROWID"))
                AbreTabela.SqlSELECT (SQL)
                TblConsDup.MoveNext
            Wend
            Set TblConsDup = Nothing
            '********************************************************************************************************************
            SQL = " UPDATE VendaEcfProdTmp SET " + Chr(13)
            SQL = SQL + " Quantidade = " + MSqlNum(TblConsTot("Quantidade")) + "," + Chr(13)
            SQL = SQL + " Unitario = " + MSqlNum(TblConsTot("Total") / TblConsTot("Quantidade")) + "," + Chr(13)
            SQL = SQL + " Total = " + MSqlNum(TblConsTot("Total")) + " " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Set TblConsTot = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfProdTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaEcfProdTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfProd " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub CmdOkEfetivar_Click(Index As Integer)
    If TxtGridProduto(0) <> "" Then
        MsgBox UCase("Passe a alteração nos produtos ..."), , UCase("Atenção !!!")
        TxtGridProduto(0).SetFocus
        Exit Sub
    End If
    Botao_Gravar
End Sub
Private Sub CmdCalcular_Click(Index As Integer)
    Screen.MousePointer = vbHourglass
    Calcular
    Screen.MousePointer = 0
End Sub
Private Sub Gravar_Tabela()
    If LblBloqueio.Visible = True Then
        MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO COM BLOQUEIO FINAL"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtCanceladoOk = "X" Then
        SQL = " UPDATE VendaEcfFiscaisTmp SET "
        SQL = SQL + " Aliquota = " + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + " IcmsBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsST = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IcmsImposto = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiBase = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiIsento = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiOutras = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiCredito = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " IpiImposto = " + MSqlStr("0") + " " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        TxtSegFrete = ""
        TxtDespAces = ""
        TxtDesconto = ""
        TxtDescontoRateio = ""
        TxtBaseIcms = ""
        TxtBaseIcmsSt = ""
        TxtIcms = ""
        TxtIpi = ""
        TxtIcmsST = ""
        TxtOutrosDescontos = ""
        TxtValorContabil = ""
        TxtValorTotal = ""
        TxtValorGlobal = ""
        TxtContabilCalcular = ""
        TxtFiscaisCalcular = ""
    End If
    If Opcao <> "E" Then
        '************************************************************************************************************************
        SQL = "SELECT COUNT(*) FROM VendaEcfItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        QtdItem = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT COUNT(*) FROM VendaEcfProdTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        QtdProd = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        If QtdProd = 0 And QtdItem <> 0 Then
            SQL = "INSERT INTO VendaEcfProdTmp (Registro,Produto,Quantidade,Unitario,Total)" + Chr(13)
            SQL = SQL + " SELECT Registro,Produto,Quantidade,Unitario,Total FROM VendaEcfItemTmp"
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "########"
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = TxtEcf: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Inicial": CpoTxt(NCpo) = TxtInicial: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Final": CpoTxt(NCpo) = TxtFinal: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = TxtRegFiscal: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = TxtIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cancelado": CpoTxt(NCpo) = TxtCancelado: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = TxtDesconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoRateio": CpoTxt(NCpo) = TxtDescontoRateio: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = TxtBaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsSt": CpoTxt(NCpo) = TxtBaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = TxtIcmsST: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = TxtValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = TxtValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = TxtAssociado: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = TxtComissao: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = TxtValorGlobal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = TxtUsuarioCadastro: CpoMas(NCpo) = "A30"
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* FISCAIS 3 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = TxtConferidoOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "GerencialOk": CpoTxt(NCpo) = TxtGerencialOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "GemsOK": CpoTxt(NCpo) = TxtGemsOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = TxtCanceladoOk: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* PRODUTO **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE FROM VendaEcfItem WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* FISCAIS **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE FROM VendaEcfFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PROD *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE FROM VendaEcfProd WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* AJUSTANDO ImpostoS ***********************************************************
    '****************************************************************************************************************************
    SQL = "UPDATE VendaEcfFiscaisTmp SET "
    SQL = SQL + " IcmsImposto = TRUNC(IcmsBase * Aliquota + .5)/100 ,"
    SQL = SQL + " IpiImposto = TRUNC(IpiCredito * 100 + .5)/100"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** ORCAMENTO ********************************************************************
        '************************************************************************************************************************
        If TabelaExiste("VendaOrc") = True Then
            SQL = "SELECT Registro FROM VendaOrc WHERE Ecf = " + MSqlStr(TxtRegistro)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                SQL = "DELETE FROM VendaOrcVencimento WHERE Registro = " + AspTip + TblCons("Registro") + AspTip
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = "DELETE FROM VendaOrcItem WHERE Registro = " + AspTip + TblCons("Registro") + AspTip
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = "DELETE FROM VendaOrcSubItem WHERE Registro = " + AspTip + TblCons("Registro") + AspTip
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = "DELETE FROM VendaOrc WHERE Registro = " + AspTip + TblCons("Registro") + AspTip
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        SQL = "DELETE FROM VendaEcfSubItem WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE FROM VendaEcfDist WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE FROM VendaEcf WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Or Opcao = "D" Then
        MultReg = TxtRegistro
        Screen.MousePointer = vbHourglass
        SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCons("Registro")) Then
            TxtRegistro = TblWorkEmp("Empresa") + "000001"
        Else
            TxtRegistro = CStr(Val(TblCons("Registro")) + 1)
        End If
        Set TblCons = Nothing
        TxtRegistro = PFormat(TxtRegistro, "########")
        CpoTxt(1) = TxtRegistro
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
10
        SQL = "SELECT * FROM VendaEcf WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            TxtRegistro = PFormat(TxtRegistro, "########")
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO VendaEcf(" + Chr(13)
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
        If MultReg <> TxtRegistro Then
            '********************************************************************************************************************
            '************************************* PRODUTO **********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcfItemTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PARCELA **********************************************************************
            '********************************************************************************************************************
            '************************************* FISCAIS **********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcfFiscaisTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PROD *************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcfProdTmp SET "
            SQL = SQL + " Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcfItem "
        SQL = SQL + " SELECT * FROM VendaEcfItemTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PROD *************************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcfProd "
        SQL = SQL + " SELECT * FROM VendaEcfProdTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcfFiscais "
        SQL = SQL + " SELECT * FROM VendaEcfFiscaisTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If MultReg <> TxtRegistro And Opcao = "I" Then
            MsgBox "Código Alterado ...", vbExclamation, "Atenção ! ! !"
        End If
        GoTo ExitSub
    End If
    If Not (Opcao = "I" Or Opcao = "D") Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE VendaEcf SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro=" + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcfItem "
        SQL = SQL + " SELECT * FROM VendaEcfItemTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcfFiscais "
        SQL = SQL + " SELECT * FROM VendaEcfFiscaisTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PROD *************************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcfProd "
        SQL = SQL + " SELECT * FROM VendaEcfProdTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        GoTo ExitSub
    End If
ExitSub:
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    '********************************************* SUBITEM **********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE VendaEcfSubItem " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " AND Produto NOT IN (SELECT Produto FROM VendaEcfProd WHERE Registro = " + MSqlStr(TxtRegistro) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    AjustarSubItem = False
End Sub
Private Sub Limpa_Campos()
    '****************************************************************************************************************************
    If VerificacaoContabil = True Then Exit Sub
    '****************************************************************************************************************************
    '********************************************* SUBITEM **********************************************************************
    '****************************************************************************************************************************
    If TxtRegistro <> "" And AjustarSubItem = True Then
        SQL = " DELETE VendaEcfSubItem " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
        SQL = SQL + " AND Produto NOT IN (SELECT Produto FROM VendaEcfSubItem WHERE Registro = " + MSqlStr(TxtRegistro) + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    AjustarSubItem = False
    '****************************************************************************************************************************
    FraImportar.Visible = False
    '****************************************************************************************************************************
    FraDistribuicao.Visible = False
    FraDistribuicao.Visible = False
    LblDistribuicao.Visible = False
    CmdDistrOk.Visible = False
    '****************************************************************************************************************************
    TxtRegistro = ""
    CmdEmissao(1).Enabled = False
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    LblBloqueio.Visible = False
    TxtData = ""
    TxtEmpresa = ""
    LblEmpresaDescricao.Caption = ""
    TxtEcf = ""
    TxtInicial = ""
    TxtFinal = ""
    TxtRegFiscal = ""
    LblStatus = ""
    TxtUsuarioCadastro = ""
    TxtIcms = ""
    TxtCancelado = ""
    TxtDesconto = ""
    TxtDescontoRateio = ""
    TxtBaseIcms = ""
    TxtBaseIcmsSt = ""
    TxtIcmsST = ""
    TxtValorContabil = ""
    TxtValorTotal = ""
    TxtAssociado = ""
    TxtComissao = ""
    TxtValorGlobal = ""
    LblAssociadoDescricao.Caption = ""
    TxtTipoMovimento = ""
    TxtCfop = ""
    LblTipoMovimentoDescricao.Caption = ""
    For A = 0 To 4
        LblNavegacao(A) = ""
    Next A
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    For A = 0 To 10
        TxtGridProduto(A) = ""
    Next A
    ScrollProduto.Value = 60
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridProduto.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridProduto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProduto.DataSource = TblGridProduto
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    TxtObservacao = ""
    TxtConferidoOk = ""
    TxtGerencialOk = ""
    TxtGemsOk = ""
    TxtCanceladoOk = ""
    '****************************************************************************************************************************
    '********************************************* FISCAIS 3 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    For A = 0 To 10
        TxtGridFiscais(A) = ""
    Next A
    ScrollFiscais.Value = 60
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridFiscais.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFiscais.DataSource = TblGridFiscais
    '****************************************************************************************************************************
    '********************************************* PROD *************************************************************************
    '****************************************************************************************************************************
    For A = 0 To 5
        TxtGridProd(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE VendaEcfProdTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaEcfProd.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridVendaEcfProd.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProd.DataSource = TblGridVendaEcfProd
    '****************************************************************************************************************************
    '********************************************* DIST *************************************************************************
    '****************************************************************************************************************************
    ListaDistribuicao.Clear
    ListaAnalise.Clear
    ListaAnaliseGems.Clear
    ListaAnaliseProduto.Clear
    ListaAnaliseEcf.Clear
    TxtAnaliseMin = ""
    TxtAnaliseMax = ""
    '****************************************************************************************************************************
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If Opcao = "M" Then GoTo 1000
    TabNavegacao.Tab = 0
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    If TxtData = "" Then TxtData.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtEcf = "" Then TxtEcf.SetFocus: Exit Sub
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        If TxtInicial = "" Then TxtInicial.SetFocus: Exit Sub
        If TxtFinal = "" Then TxtFinal.SetFocus: Exit Sub
    End If
    If TxtUsuarioCadastro = "" Then TxtUsuarioCadastro.SetFocus: Exit Sub
    If TxtIcms = "" Then TxtIcms = "0"
    If TxtCancelado = "" Then TxtCancelado = "0"
    If TxtDesconto = "" Then TxtDesconto = "0"
    If TxtDescontoRateio = "" Then TxtDescontoRateio = "0"
    If TxtBaseIcms = "" Then TxtBaseIcms = "0"
    If TxtBaseIcmsSt = "" Then TxtBaseIcmsSt = "0"
    If TxtIcmsST = "" Then TxtIcmsST = "0"
    If TxtValorContabil = "" Then TxtValorContabil = "0"
    If TxtValorTotal = "" Then TxtValorTotal = "0"
    If TxtAssociado = "" Then TxtAssociado = "0000": DescricaoAssociado
    If TxtComissao = "" Then TxtComissao = "0"
    If TxtValorGlobal = "" Then TxtValorGlobal = "0"
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    If TxtCfop = "" Then TxtCfop.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 1
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 2
    'If TxtObservacao = "" then   TxtObservacao.SetFocus: Exit Sub
    'If TxtConferidoOk = "" Then  TxtConferidoOk.SetFocus: Exit Sub
    'If TxtGerencialOk = "" Then  TxtGerencialOk.SetFocus: Exit Sub
    'If TxtGemsOK = "" Then  TxtGemsOK.SetFocus: Exit Sub
    'If TxtCanceladoOk = "" Then  TxtCanceladoOk.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* FISCAIS 3 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* GRID *************************************************************************
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
1000
    If Opcao = "I" Or Opcao = "A" Then
        If TxtConferidoOk <> "X" Then
            Msg = MsgBox("Deseja marcar como conferido este PEDIDO ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
            If Msg = vbYes Then
                TxtConferidoOk = "X"
            End If
        End If
    End If
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TabNavegacao_DblClick()
    Screen.MousePointer = 0
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    '****************************************************************************************************************************
    CmdEmissao(1).Enabled = False
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 1 Then
        ScrollProduto.Value = 60
        FraProdutoNavega.Left = 60
        FraProdutoDados.Left = 60
    End If
    If TabNavegacao.Tab = 2 Then
        ScrollFiscais.Value = 60
        FraFiscaisNavega.Left = 60
        FraFiscaisDados.Left = 60
    End If
    If TabNavegacao.Tab = 4 Then
        ScrollProd.Value = 60
        FraProdNavega.Left = 60
        FraProdDados.Left = 60
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    AjustarNumeracao
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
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
        OptEcf.Visible = True
        OptData.Visible = True
        Navega.Visible = True
        CmdConferidoGeral.Visible = Fisco
        If CmdConferidoGeral.Visible = True Then
            OptRegistro.Value = True
            If CmdConferidoGeral.Visible = True Then CmdConferidoGeral.SetFocus
        ElseIf CmdConferidoGeral.Visible = True Then
            OptRegistro.SetFocus
        End If
    End If
    If Button.Key = "CmdListar" Then
        FrmRelVendaEcf.Show
        Unload Me
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridVendaEcf.Show
    End If
    If Button.Key = "CmdAnalisar" Then
        CmdAnaliseAjustar.Enabled = False
        Desativa_Botao
        AnalisarValor
        Exit Sub
    End If
    If Button.Key = "CmdEfetivar" Then
        Opcao = "M"
        Desativa_Botao
        Gravar.Caption = "&Alterar efetivação"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdImportar" Then
        TabNavegacao.Tab = 0
        ImportarOk = False
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            LblMsn.Caption = "IMPORTAÇÃO DE CHECKOUTS"
            LblTermometro1.Visible = False
            LblTermometro2.Visible = False
            Termometro1.Visible = False
            Termometro2.Visible = False
            FraImportar.Visible = True
            CmdOkMarca.SetFocus
            'ImportarDbf
        Else
            ImportarEcf
        End If
        Exit Sub
    End If
    If Button.Key = "CmdEcf" Then
        Desativa_Botao
        FraEcf.Visible = True
        For A = 0 To 4
            LblNavegacao(A).Visible = False
        Next A
        Limpa_Campos
        TabNavegacao.Tab = 0
        TabNavegacao.Visible = False
        '************************************************************************************************************************
        MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtIni = MascRetSql
        MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
        '************************************************************************************************************************
        SQL = "SELECT Count(*) FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND Inicial IS NULL"
        SQL = SQL + " AND Final IS NULL"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not IsNull(TblCons(0)) Then
            If TblCons(0) > 0 Then
                CmdEmissao(1).Enabled = True
                CmdEmissao(1).Caption = "A Emitir : " + CStr(TblCons(0))
                CmdEmissao(1).SetFocus
                Exit Sub
            End If
        End If
        Set TblCons = Nothing
    End If
    If Button.Key = "CmdDistribuicao" Then
        LblDistMsn.Caption = "DISTRIBUIÇÃO DE PRODUTOS"
        LblDistTermometro1.Visible = False
        LblDistTermometro2.Visible = False
        TermometroDist1.Visible = False
        TermometroDist2.Visible = False
        FraDistribuicao.Visible = True
        LblDistribuicao.Visible = True
        CmdDistrOk.Visible = True
        TabNavegacao.Visible = False
        Distribuicao
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdConferidoGeral_Click()
    Me.Hide
    Msg = MsgBox("Deseja realmente Calcular e Conferir PEDIDOS Automaticamente" + " ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbNo Then
        Me.Show: DoEvents
        Exit Sub
    End If
    Screen.MousePointer = 0
    Transfer = "": Me.Hide
    FrmSelDataPeriodo.Show 1
    CmdConferidoGeralOk
End Sub
Private Sub CmdConferidoGeralOk()
    Me.Show: DoEvents
    If Transfer = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = Left(Transfer, 10): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Right(Transfer, 10): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM VendaEcf WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            MsgBox "Não há registro nesta Data desta Empresa...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    TblVendaEcf.MoveFirst
    While Not (TblVendaEcf.EOF)
        Ler_Tabela
        Calcular
        If TxtEcf > 50 Then
            '********************************************************************************************************************
            TxtInicial = "000000"
            TxtFinal = "000000"
            '********************************************************************************************************************
            TxtCancelado = "0,00"
            TxtBaseIcms = "0,00"
            TxtIcms = "0,00"
            TxtValorContabil = "0,00"
            TxtDesconto = "0,00"
            TxtDescontoRateio = "0,00"
            TxtBaseIcmsSt = "0,00"
            TxtIcmsST = "0,00"
            TxtValorTotal = "0,00"
            '********************************************************************************************************************
            TxtGerencialOk = "X"
            '********************************************************************************************************************
        End If
        DoEvents
        TxtConferidoOk = "X"
        If MVal(TxtNota) <> 0 Then TxtEmitidoOk = "X"
        Gravar_Tabela
        DoEvents
        Navega.Value = Navega.Value + 1
        '************************************************************************************************************************
        SQL = "DELETE FROM VendaEcfFiscais WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcfFiscais "
        SQL = SQL + " SELECT * FROM VendaEcfFiscaisTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Gravar_Tabela
        TblVendaEcf.MoveNext
    Wend
    Set TblVendaEcf = Nothing
    Unload Me
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM VendaEcf WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
            If Not (TblVendaEcf.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção ! ! !"
                TabNavegacao.Tab = 0: TxtRegistro.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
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
Private Sub CmdGerencial_Click()
    Msg = MsgBox("Deseja Transformar em Gerêncial ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbYes Then
        SQL = "DELETE VendaEcfFiscaisTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        DisplayFiscais
        '************************************************************************************************************************
        SQL = "DELETE VendaEcfItemTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        DisplayProduto
        '************************************************************************************************************************
        TxtInicial = "000000"
        TxtFinal = "000000"
        '************************************************************************************************************************
        TxtCancelado = "0,00"
        TxtBaseIcms = "0,00"
        TxtIcms = "0,00"
        TxtValorContabil = "0,00"
        TxtDesconto = "0,00"
        TxtDescontoRateio = "0,00"
        TxtBaseIcmsSt = "0,00"
        TxtIcmsST = "0,00"
        TxtValorTotal = "0,00"
        '************************************************************************************************************************
        TxtGerencialOk = "X"
    End If
End Sub
Private Sub Gravar_Click()
    If VerificacaoContabil = True Then
        Unload Me
        Exit Sub
    End If
    If Opcao = "I" Then
        Calcular
    End If
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
10
    Gravar.Enabled = False
    If VerificacaoContabil = True Then
        Unload Me
        Exit Sub
    End If
    TabNavegacao.Tab = 0: TxtRegistro.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblVendaEcf.MoveFirst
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
    If TblVendaEcf.BOF Then Exit Sub
    TblVendaEcf.MovePrevious
    If TblVendaEcf.BOF Then Exit Sub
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
    If TblVendaEcf.EOF Then Exit Sub
    TblVendaEcf.MoveNext
    If TblVendaEcf.EOF Then Exit Sub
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
    TblVendaEcf.MoveLast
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
    TblVendaEcf.MoveFirst
    TblVendaEcf.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 0
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
    If Dba = False Then SQL = SQL + " AND GerencialOk IS NULL"
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) = 0 Then
            MsgBox "Não há registro a ser consultado entre " + Chr(13) + Chr(13) + "       " + CStr("01/" + Format(TblWorkEmp("Data"), "MM/YYYY")) + " e " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")), vbExclamation, "Atenção ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
    If Dba = False Then SQL = SQL + " AND GerencialOk IS NULL"
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    TblVendaEcf.MoveFirst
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
Private Sub OptEcf_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
    If Dba = False Then SQL = SQL + " AND GerencialOk IS NULL"
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) = 0 Then
            MsgBox "Não há registro a ser consultado entre " + Chr(13) + Chr(13) + "       " + CStr("01/" + Format(TblWorkEmp("Data"), "MM/YYYY")) + " e " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")), vbExclamation, "Atenção ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf WHERE   Data  BETWEEN " + DtIni + " AND " + DtFin
    If Dba = False Then SQL = SQL + " AND GerencialOk IS NULL"
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Ecf, Data"
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    TblVendaEcf.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEcf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptData_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY"): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
    If Dba = False Then SQL = SQL + " AND GerencialOk IS NULL"
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) = 0 Then
            MsgBox "Não há registro a ser consultado entre " + Chr(13) + Chr(13) + "       " + CStr("01/" + Format(TblWorkEmp("Data"), "MM/YYYY")) + " e " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")), vbExclamation, "Atenção ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf WHERE   Data  BETWEEN " + DtIni + " AND " + DtFin
    If Dba = False Then SQL = SQL + " AND GerencialOk IS NULL"
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Data,Ecf "
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    TblVendaEcf.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If VerificacaoContabil = True Then Exit Sub
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If TxtRegistro = "" Then
        If Opcao = "I" Then
            If IsNull(TblVendaEcf("Registro")) Then
                TxtRegistro = TblWorkEmp("Empresa") + "000001"
            Else
                TxtRegistro = CStr(Val(TblVendaEcf("Registro")) + 1)
            End If
        Else
            If IsNull(TblVendaEcf("Registro")) Then
                TxtRegistro = TblWorkEmp("Empresa") + "000000"
            Else
                TxtRegistro = CStr(Val(TblVendaEcf("Registro")))
            End If
        End If
    End If
    TxtRegistro = PFormat(TxtRegistro, "########")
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
        FrmGridVendaEcf.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        If VerificacaoContabil = True Then KeyAscii = 0: Exit Sub
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TabelaCriada = False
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
    If VerificacaoContabil = False Then
        MascTip = "########": MascCpo = TxtRegistro: Mascara: TxtRegistro = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    End If
    CriarTabelaTmp
    LblNavegacaoDescricao
    SQL = "SELECT Registro , CanceladoOk , GemsOk FROM VendaEcf WHERE Registro = " + MSqlStr(TxtRegistro)
    If Dba = False Then SQL = SQL + " AND GerencialOk IS NULL"
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaEcf.EOF) Then
        If VerificacaoContabil = False Then
            If Opcao <> "M" Then
                If TblVendaEcf("CanceladoOk") = "X" Then
                    Ler_Tabela
                    Me.Hide: MsgBox "Registro Cancelado", vbExclamation, "Atenção ! ! !": Me.Show: DoEvents
                    Exit Sub
                End If
            End If
        End If
        If Opcao = "I" Then
            Ler_Tabela
            Me.Hide: MsgBox "Já Cadastrado", vbExclamation, "Atenção ! ! !": Me.Show: DoEvents
            Limpa_Campos
            TabNavegacao.Tab = 0: TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "D" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "M" Then
            TabNavegacao.Tab = 3
            TxtConferidoOk.SetFocus
        End If
        
        
        If Opcao = "A" Or Opcao = "E" Then
            If CaminhoOracle <> "SAVEG" Then
                If TblVendaEcf("GemsOk") = "X" Then
                    Me.Hide: MsgBox "Já Gerado Gems, Não  poderá ser Mudado", vbExclamation, "Atenção ! ! !": Me.Show: DoEvents
                    Ler_Tabela
                    TabNavegacao.Tab = 0
                    On Error Resume Next
                    TxtRegistro.SetFocus
                    Exit Sub
                End If
            End If
        End If
        
        If Opcao = "A" Or Opcao = "M" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "M" Or Opcao = "D" Or Opcao = "E" Or Opcao = "V" Then
            Me.Hide: MsgBox "Não Cadastrado", vbExclamation, "Atenção ! ! !": Me.Show: DoEvents
            TabNavegacao.Tab = 0: TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtRegistro <> "" And MVal(TxtEmpresa) = 0 Then TxtEmpresa = TblWorkEmp("Empresa")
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
    If Not (TblCons.EOF) Then
        SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        Set TblConsCep = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCep.EOF) Then
            LblEmpresaDescricao.Caption = TblCons("Nome") + "-" + TblConsCep("UF")
        End If
        Set TblConsCep = Nothing
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAssociado_GotFocus()
    If TxtRegistro <> "" And TxtAssociado = "" Then TxtAssociado = "0000"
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
            MsgBox "Associado Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtAssociado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtData_GotFocus()
    If Opcao = "I" And (TxtData = "" Or MVal(TxtData) = 0) Then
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
        LblNavegacaoDescricao
    End If
End Sub
Private Sub TxtIcms_GotFocus()
    TxtIcms.SelStart = 0
    TxtIcms.SelLength = Len(TxtIcms)
    TxtIcms.BackColor = &H80000016
End Sub
Private Sub TxtIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcms_LostFocus()
    TxtIcms.BackColor = &H80000005
    If Len(TxtIcms) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcms: Mascara: TxtIcms = MascRet
    End If
End Sub
Private Sub TxtCancelado_GotFocus()
    TxtCancelado.SelStart = 0
    TxtCancelado.SelLength = Len(TxtCancelado)
    TxtCancelado.BackColor = &H80000016
End Sub
Private Sub TxtCancelado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCancelado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCancelado_LostFocus()
    TxtCancelado.BackColor = &H80000005
    If Len(TxtCancelado) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtCancelado: Mascara: TxtCancelado = MascRet
    End If
End Sub
Private Sub TxtDesconto_GotFocus()
    TxtDesconto.SelStart = 0
    TxtDesconto.SelLength = Len(TxtDesconto)
    TxtDesconto.BackColor = &H80000016
End Sub
Private Sub TxtDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDesconto_LostFocus()
    TxtDesconto.BackColor = &H80000005
    If Len(TxtDesconto) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDesconto: Mascara: TxtDesconto = MascRet
    End If
End Sub
Private Sub TxtDescontoRateio_GotFocus()
    TxtDescontoRateio.SelStart = 0
    TxtDescontoRateio.SelLength = Len(TxtDescontoRateio)
    TxtDescontoRateio.BackColor = &H80000016
End Sub
Private Sub TxtDescontoRateio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescontoRateio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescontoRateio_LostFocus()
    TxtDescontoRateio.BackColor = &H80000005
    If Len(TxtDescontoRateio) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDescontoRateio: Mascara: TxtDescontoRateio = MascRet
    End If
End Sub
Private Sub TxtBaseipi_GotFocus()
    TxtBaseIpi.SelStart = 0
    TxtBaseIpi.SelLength = Len(TxtBaseIpi)
    TxtBaseIpi.BackColor = &H80000016
End Sub
Private Sub TxtBaseipi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBaseipi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseipi_LostFocus()
    TxtBaseIpi.BackColor = &H80000005
    If Len(TxtBaseIpi) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtBaseIpi: Mascara: TxtBaseIpi = MascRet
    End If
End Sub
Private Sub TxtBaseIcms_GotFocus()
    TxtBaseIcms.SelStart = 0
    TxtBaseIcms.SelLength = Len(TxtBaseIcms)
    TxtBaseIcms.BackColor = &H80000016
End Sub
Private Sub TxtBaseIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBaseIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseIcms_LostFocus()
    TxtBaseIcms.BackColor = &H80000005
    If Len(TxtBaseIcms) <> 0 Then
        TxtBaseIcms = PFormat(TxtBaseIcms, "999999999999#,##")
    End If
End Sub
Private Sub TxtBaseIcmsSt_GotFocus()
    TxtBaseIcmsSt.SelStart = 0
    TxtBaseIcmsSt.SelLength = Len(TxtBaseIcmsSt)
    TxtBaseIcmsSt.BackColor = &H80000016
End Sub
Private Sub TxtBaseIcmsSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBaseIcmsSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseIcmsSt_LostFocus()
    TxtBaseIcmsSt.BackColor = &H80000005
    If Len(TxtBaseIcmsSt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtBaseIcmsSt: Mascara: TxtBaseIcmsSt = MascRet
    End If
End Sub
Private Sub TxtIcmsSt_GotFocus()
    TxtIcmsST.SelStart = 0
    TxtIcmsST.SelLength = Len(TxtIcmsST)
    TxtIcmsST.BackColor = &H80000016
End Sub
Private Sub TxtIcmsSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIcmsSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsSt_LostFocus()
    TxtIcmsST.BackColor = &H80000005
    If Len(TxtIcmsST) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsST: Mascara: TxtIcmsST = MascRet
    End If
End Sub
Private Sub TxtValorContabil_GotFocus()
    TxtValorContabil.SelStart = 0
    TxtValorContabil.SelLength = Len(TxtValorContabil)
    TxtValorContabil.BackColor = &H80000016
End Sub
Private Sub TxtValorContabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorContabil_LostFocus()
    TxtValorContabil.BackColor = &H80000005
    If Len(TxtValorContabil) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorContabil: Mascara: TxtValorContabil = MascRet
    End If
End Sub
Private Sub TxtValorTotal_GotFocus()
    TxtValorTotal.SelStart = 0
    TxtValorTotal.SelLength = Len(TxtValorTotal)
    TxtValorTotal.BackColor = &H80000016
End Sub
Private Sub TxtValorTotal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorTotal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtUsuarioCadastro.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorTotal_LostFocus()
    TxtValorTotal.BackColor = &H80000005
    If Len(TxtValorTotal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorTotal: Mascara: TxtValorTotal = MascRet
    End If
End Sub
Private Sub TxtValorGlobal_GotFocus()
    TxtValorGlobal.SelStart = 0
    TxtValorGlobal.SelLength = Len(TxtValorGlobal)
    TxtValorGlobal.BackColor = &H80000016
End Sub
Private Sub TxtValorGlobal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorGlobal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtUsuarioCadastro.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorGlobal_LostFocus()
    TxtValorGlobal.BackColor = &H80000005
    If Len(TxtValorGlobal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorGlobal: Mascara: TxtValorGlobal = MascRet
    End If
End Sub
Private Sub TxtComissao_Change()
    LblComissaoPadrao = TxtComissao
End Sub
Private Sub TxtComissao_GotFocus()
    TxtComissao.SelStart = 0
    TxtComissao.SelLength = Len(TxtComissao)
    TxtComissao.BackColor = &H80000016
End Sub
Private Sub TxtComissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtComissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComissao_LostFocus()
    TxtComissao.BackColor = &H80000005
    If Len(TxtComissao) <> 0 Then
        MascTip = "99#,###": MascCpo = TxtComissao: Mascara: TxtComissao = MascRet
    End If
End Sub
Private Sub TxtEcf_GotFocus()
    TxtEcf.SelStart = 0
    TxtEcf.SelLength = Len(TxtEcf)
    TxtEcf.BackColor = &H80000016
End Sub
Private Sub TxtEcf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEcf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEcf_LostFocus()
    TxtEcf.BackColor = &H80000005
    If Len(TxtEcf) <> 0 Then
        MascTip = "##": MascCpo = TxtEcf: Mascara: TxtEcf = MascRet
    End If
End Sub
Private Sub TxtInicial_GotFocus()
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
    TxtInicial.BackColor = &H80000016
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInicial_LostFocus()
    TxtInicial.BackColor = &H80000005
    If Len(TxtInicial) <> 0 Then
        MascTip = "######": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    End If
End Sub
Private Sub TxtFinal_GotFocus()
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
    TxtFinal.BackColor = &H80000016
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFinal_LostFocus()
    TxtFinal.BackColor = &H80000005
    If Len(TxtFinal) <> 0 Then
        MascTip = "######": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    End If
End Sub
Private Sub TxtRegFiscal_GotFocus()
    TxtRegFiscal.SelStart = 0
    TxtRegFiscal.SelLength = Len(TxtRegFiscal)
    TxtRegFiscal.BackColor = &H80000016
End Sub
Private Sub TxtRegFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegFiscal_LostFocus()
    TxtRegFiscal.BackColor = &H80000005
    If Len(TxtRegFiscal) <> 0 Then
        MascTip = "##########": MascCpo = TxtRegFiscal: Mascara: TxtRegFiscal = MascRet
    End If
End Sub
Private Sub TxtTipomovimento_GotFocus()
    Screen.MousePointer = 0
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipomovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipomovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipomovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipomovimento
    End If
End Sub
Private Sub DescricaoTipomovimento()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoMovimentoDescricao.Caption = TblCons("Nome")
        TxtCfop = "5" + Mid(TblCons("Cfop"), 2)
    Else
        LblTipoMovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtTipoMovimento.SetFocus
        End If
    End If
    If Not (IsNull(TblCons("Outra_2"))) Then
        LblTipoMovimentoDescricao.Caption = LblTipoMovimentoDescricao.Caption + "-VENDA"
    End If
End Sub
Private Sub TxtCfop_GotFocus()
    Screen.MousePointer = 0
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        MascTip = "####": MascCpo = TxtCfop: Mascara: TxtCfop = MascRet
        DescricaoCfop
    End If
End Sub
Private Sub DescricaoCfop()
    On Error Resume Next
    SQL = "SELECT * FROM LivCfop WHERE Codigo = " + AspTip + TxtCfop + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfopDescricao.Caption = TblCons("Nome")
        If TxtCfop = "" Then TxtCfop = TblCons("Cfop")
    Else
        LblCfopDescricao.Caption = ""
        If TxtCfop <> "" Then
            MsgBox "Cfop Não Cadastrado : " + TxtCfop, vbExclamation, "Atenção ! ! !"
            TxtCfop = ""
            TxtCfop.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtUsuarioCadastro_GotFocus()
    If TxtRegistro <> "" And TxtUsuarioCadastro = "" Then TxtUsuarioCadastro = Usuariooracle
    TxtUsuarioCadastro.SelStart = 0
    TxtUsuarioCadastro.SelLength = Len(TxtUsuarioCadastro)
    TxtUsuarioCadastro.BackColor = &H80000016
End Sub
Private Sub TxtUsuarioCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuarioCadastro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao = Observacao + "   " + TxtObservacao
    Observacao = ""
    MensStatusBar "[F1]-Grid"
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        Observacao = TxtObservacao
        TxtObservacao = ""
        FocoPoint = True
        Set Foco = Me.TxtObservacao
        FrmGridVendaObservacao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    MensStatusBar ""
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub MontaDecreto()
    If TxtRegistro = "" Then Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: TxtEmpresa.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 0: TxtTipoMovimento.SetFocus: Exit Sub
    If TxtCfop = "" Then TabNavegacao.Tab = 0: TxtCfop.SetFocus: Exit Sub
    '****************************************************************************************************************************
    SQL = " SELECT CadProduto.Decreto AS Decreto "
    SQL = SQL + " FROM "
    SQL = SQL + " VendaEcfItemTmp,CadProduto "
    SQL = SQL + " WHERE "
    SQL = SQL + " VendaEcfItemTmp.Produto = CadProduto.Codigo "
    SQL = SQL + " GROUP BY CadProduto.Decreto"
    SQL = SQL + " ORDER BY CadProduto.Decreto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Decreto = ""
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Chave = TblCons("Decreto") + "-" + UF + "-" + TxtCfop
            '********************************************************************************************************************
            SQL = "SELECT Decreto FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsDecreto.EOF) Then
                If Len(Decreto) > 0 And Not IsNull(TblConsDecreto("Decreto")) Then
                    Decreto = Decreto + "/" + Trim(TblConsDecreto("Decreto"))
                Else
                    Decreto = Trim(TblConsDecreto("Decreto"))
                End If
            End If
            Set TblConsDecreto = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Decreto = "[" + Trim(Decreto) + "]"
    For A = 1 To 3
        TxtObservacao = Replace(TxtObservacao, Decreto, "")
    Next A
    TxtObservacao = Trim(TxtObservacao) + Decreto
    TxtObservacao = Replace(TxtObservacao, "[]", "")
End Sub
Private Sub TxtConferidoOk_DblClick()
    If Trim(TxtConferidoOk) = "" Then TxtConferidoOk = "X": SendKeys "{TAB}": Exit Sub
    If TxtConferidoOk = "X" Then TxtConferidoOk = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConferidoOk_GotFocus()
    TxtConferidoOk.SelStart = 0
    TxtConferidoOk.SelLength = Len(TxtConferidoOk)
    TxtConferidoOk.BackColor = &H80000016
End Sub
Private Sub TxtConferidoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConferidoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtConferidoOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtConferidoOk_LostFocus()
    TxtConferidoOk.BackColor = &H80000005
End Sub
Private Sub TxtGemsOK_DblClick()
    If Trim(TxtGemsOk) = "" Then TxtGemsOk = "X": SendKeys "{TAB}": Exit Sub
    If TxtGemsOk = "X" Then TxtGemsOk = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtGemsOK_GotFocus()
    TxtGemsOk.SelStart = 0
    TxtGemsOk.SelLength = Len(TxtGemsOk)
    TxtGemsOk.BackColor = &H80000016
End Sub
Private Sub TxtGemsOK_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGemsOK_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtGemsOK_DblClick: KeyAscii = 0
End Sub
Private Sub TxtGemsOK_LostFocus()
    TxtGemsOk.BackColor = &H80000005
End Sub
Private Sub TxtCanceladoOk_DblClick()
    If Trim(TxtCanceladoOk) = "" Then TxtCanceladoOk = "X": SendKeys "{TAB}": Exit Sub
    If TxtCanceladoOk = "X" Then TxtCanceladoOk = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCanceladoOk_GotFocus()
    TxtCanceladoOk.SelStart = 0
    TxtCanceladoOk.SelLength = Len(TxtCanceladoOk)
    TxtCanceladoOk.BackColor = &H80000016
End Sub
Private Sub TxtCanceladoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCanceladoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtCanceladoOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtCanceladoOk_LostFocus()
    TxtCanceladoOk.BackColor = &H80000005
End Sub
Private Sub LblNavegacaoDescricao()
    Texto = "REGISTRO:" + TxtRegistro + "   DATA:" + TxtData
    For A = 0 To 4
        LblNavegacao(A) = Texto
    Next A
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* PRODUTO **********************************************************************
    '****************************************************************************************************************************
    PosL = 360
    ScrollProduto.Min = 60
    ScrollProduto.Value = 60
    ScrollProduto.Max = 60
    For A = 0 To 10
        TxtGridProduto(A).Alignment = DBGridProduto.Columns(A).Alignment
        TxtGridProduto(A).Top = 0
        TxtGridProduto(A).Left = PosL
        TxtGridProduto(A).Width = DBGridProduto.Columns(A).Width
        ScrollProduto.Max = ScrollProduto.Max + DBGridProduto.Columns(A).Width
        PosL = PosL + DBGridProduto.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraProdutoTab.Caption = ""
    FraProduto.Caption = ""
    FraProdutoBase.Caption = ""
    FraProdutoNavega.Caption = ""
    FraProdutoDados.Caption = ""
    FraProdutoBase.BorderStyle = 0
    FraProdutoNavega.BorderStyle = 0
    FraProdutoDados.BorderStyle = 0
    FraProdutoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridProduto.Left = 100
    DBGridProduto.Top = 50
    DBGridProduto.Height = 1420
    DBGridProduto.Width = DBGridProduto.Width
    '****************************************************************************************************************************
    FraProduto.Left = 100
    FraProduto.Top = 150
    FraProduto.Height = 2800
    FraProduto.Width = 10300
    '****************************************************************************************************************************
    FraProdutoBase.Left = 500
    FraProdutoBase.Top = 120
    FraProdutoBase.Height = 2100
    FraProdutoBase.Width = 9600
    '****************************************************************************************************************************
    FraProdutoNavega.Left = 0
    FraProdutoNavega.Top = 0
    FraProdutoNavega.Height = 1500
    FraProdutoNavega.Width = DBGridProduto.Width + 100
    '****************************************************************************************************************************
    FraProdutoDados.Left = 0
    FraProdutoDados.Top = 1500
    FraProdutoDados.Height = 500
    FraProdutoDados.Width = DBGridProduto.Width + 100
    '****************************************************************************************************************************
    FraProdutoBotao.Left = 1000
    FraProdutoBotao.Top = 2300
    FraProdutoBotao.Height = 400
    FraProdutoBotao.Width = 950
    '****************************************************************************************************************************
    CmdProdutoFirst.Left = 100
    CmdProdutoFirst.Top = 500
    CmdProdutoFirst.Height = 300
    CmdProdutoFirst.Width = 300
    '****************************************************************************************************************************
    CmdProdutoPrevious.Left = 100
    CmdProdutoPrevious.Top = 800
    CmdProdutoPrevious.Height = 300
    CmdProdutoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdProdutoNext.Left = 100
    CmdProdutoNext.Top = 1100
    CmdProdutoNext.Height = 300
    CmdProdutoNext.Width = 300
    '****************************************************************************************************************************
    CmdProdutoLast.Left = 100
    CmdProdutoLast.Top = 1400
    CmdProdutoLast.Height = 300
    CmdProdutoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* FISCAIS **********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollFiscais.Min = 0
    ScrollFiscais.Value = 0
    ScrollFiscais.Max = 60
    For A = 0 To 10
        TxtGridFiscais(A).Alignment = DBGridFiscais.Columns(A).Alignment
        TxtGridFiscais(A).Top = 0
        TxtGridFiscais(A).Left = PosL
        TxtGridFiscais(A).Width = DBGridFiscais.Columns(A).Width
        ScrollFiscais.Max = ScrollFiscais.Max + DBGridFiscais.Columns(A).Width
        PosL = PosL + DBGridFiscais.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraFiscaisPrincipal.Caption = ""
    FraFiscais.Caption = ""
    FraFiscaisBase.Caption = ""
    FraFiscaisNavega.Caption = ""
    FraFiscaisDados.Caption = ""
    FraFiscaisBase.BorderStyle = 0
    FraFiscaisNavega.BorderStyle = 0
    FraFiscaisDados.BorderStyle = 0
    FraFiscaisBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridFiscais.Left = 100
    DBGridFiscais.Top = 50
    DBGridFiscais.Height = 1420
    DBGridFiscais.Width = DBGridFiscais.Width
    '****************************************************************************************************************************
    FraFiscais.Left = 100
    FraFiscais.Top = 150
    FraFiscais.Height = 2800
    FraFiscais.Width = 10300
    '****************************************************************************************************************************
    FraFiscaisBase.Left = 500
    FraFiscaisBase.Top = 120
    FraFiscaisBase.Height = 2100
    FraFiscaisBase.Width = 9600
    '****************************************************************************************************************************
    FraFiscaisNavega.Left = 0
    FraFiscaisNavega.Top = 0
    FraFiscaisNavega.Height = 1500
    FraFiscaisNavega.Width = DBGridFiscais.Width + 100
    '****************************************************************************************************************************
    FraFiscaisDados.Left = 0
    FraFiscaisDados.Top = 1500
    FraFiscaisDados.Height = 500
    FraFiscaisDados.Width = DBGridFiscais.Width + 100
    '****************************************************************************************************************************
    FraFiscaisBotao.Left = 1000
    FraFiscaisBotao.Top = 2300
    FraFiscaisBotao.Height = 400
    FraFiscaisBotao.Width = 950
    '****************************************************************************************************************************
    CmdFiscaisFirst.Left = 100
    CmdFiscaisFirst.Top = 500
    CmdFiscaisFirst.Height = 300
    CmdFiscaisFirst.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisPrevious.Left = 100
    CmdFiscaisPrevious.Top = 800
    CmdFiscaisPrevious.Height = 300
    CmdFiscaisPrevious.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisNext.Left = 100
    CmdFiscaisNext.Top = 1100
    CmdFiscaisNext.Height = 300
    CmdFiscaisNext.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisLast.Left = 100
    CmdFiscaisLast.Top = 1400
    CmdFiscaisLast.Height = 300
    CmdFiscaisLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PROD *************************************************************************
    '****************************************************************************************************************************
    PosL = 360
    ScrollProd.Min = 60
    ScrollProd.Value = 60
    ScrollProd.Max = 60
    For A = 0 To 5
        TxtGridProd(A).Alignment = DBGridProd.Columns(A).Alignment
        TxtGridProd(A).Top = 0
        TxtGridProd(A).Left = PosL
        TxtGridProd(A).Width = DBGridProd.Columns(A).Width
        ScrollProd.Max = ScrollProd.Max + DBGridProd.Columns(A).Width
        PosL = PosL + DBGridProd.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraProdPrincipal.Caption = ""
    FraProd.Caption = ""
    FraProdBase.Caption = ""
    FraProdNavega.Caption = ""
    FraProdDados.Caption = ""
    FraProdBase.BorderStyle = 0
    FraProdNavega.BorderStyle = 0
    FraProdDados.BorderStyle = 0
    FraProdBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridProd.Left = 100
    DBGridProd.Top = 50
    DBGridProd.Height = 1420
    DBGridProd.Width = DBGridProd.Width
    '****************************************************************************************************************************
    FraProd.Left = 100
    FraProd.Top = 150
    FraProd.Height = 2800
    FraProd.Width = 10300
    '****************************************************************************************************************************
    FraProdBase.Left = 500
    FraProdBase.Top = 120
    FraProdBase.Height = 2100
    FraProdBase.Width = 9600
    '****************************************************************************************************************************
    FraProdNavega.Left = 0
    FraProdNavega.Top = 0
    FraProdNavega.Height = 1500
    FraProdNavega.Width = DBGridProd.Width + 100
    '****************************************************************************************************************************
    FraProdDados.Left = 0
    FraProdDados.Top = 1500
    FraProdDados.Height = 500
    FraProdDados.Width = DBGridProd.Width + 100
    '****************************************************************************************************************************
    FraProdBotao.Left = 1000
    FraProdBotao.Top = 2300
    FraProdBotao.Height = 400
    FraProdBotao.Width = 950
    '****************************************************************************************************************************
    CmdProdFirst.Left = 100
    CmdProdFirst.Top = 500
    CmdProdFirst.Height = 300
    CmdProdFirst.Width = 300
    '****************************************************************************************************************************
    CmdProdPrevious.Left = 100
    CmdProdPrevious.Top = 800
    CmdProdPrevious.Height = 300
    CmdProdPrevious.Width = 300
    '****************************************************************************************************************************
    CmdProdNext.Left = 100
    CmdProdNext.Top = 1100
    CmdProdNext.Height = 300
    CmdProdNext.Width = 300
    '****************************************************************************************************************************
    CmdProdLast.Left = 100
    CmdProdLast.Top = 1400
    CmdProdLast.Height = 300
    CmdProdLast.Width = 300
End Sub
Private Sub ScrollProduto_Change()
    FraProdutoNavega.Left = -ScrollProduto.Value + 60
    FraProdutoDados.Left = -ScrollProduto.Value + 60
End Sub
Private Sub ScrollFiscais_Change()
    FraFiscaisNavega.Left = -ScrollFiscais.Value + 60
    FraFiscaisDados.Left = -ScrollFiscais.Value + 60
End Sub
Private Sub ScrollProd_Change()
    '****************************************************************************************************************************
    '********************************************* PROD *************************************************************************
    '****************************************************************************************************************************
    FraProdNavega.Left = -ScrollProd.Value + 60
    FraProdDados.Left = -ScrollProd.Value + 60
End Sub
'*********************************************************************************************************************************
'************************************************** PRODUTO **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdProduto_GotFocus(Index As Integer)
    ScrollProduto.Value = 60
    FraProdutoNavega.Left = -ScrollProduto.Value + 60
End Sub
Private Sub CmdProduto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdProduto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdOkEfetivar(1).SetFocus
    End If
    If KeyAscii = 13 Then CmdProduto(Index).SetFocus
End Sub
Private Sub CmdProduto_Click(Index As Integer)
    If TxtGridProduto(0) = "" Then
        TxtGridProduto(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfItemTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Produto = " + AspTip + TxtGridProduto(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaEcfItemTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Produto," + Chr(13)
        SQL = SQL + "Nome," + Chr(13)
        SQL = SQL + "Unidade," + Chr(13)
        SQL = SQL + "Quantidade," + Chr(13)
        SQL = SQL + "Unitario," + Chr(13)
        SQL = SQL + "Total," + Chr(13)
        SQL = SQL + "Icms," + Chr(13)
        SQL = SQL + "Desconto," + Chr(13)
        SQL = SQL + "BaseIcms," + Chr(13)
        SQL = SQL + "Reducao," + Chr(13)
        SQL = SQL + "Custo," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "BaseIcmsSt," + Chr(13)
        SQL = SQL + "ValorIcmsSt)" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                           'Registro
        SQL = SQL + AspTip + TxtGridProduto(0) + AspTip + "," + Chr(13)            'Produto
        SQL = SQL + AspTip + TxtGridProduto(1) + AspTip + "," + Chr(13)            'Nome
        SQL = SQL + AspTip + TxtGridProduto(2) + AspTip + "," + Chr(13)            'Unidade
        MascTip = "999999#.###": MascCpo = TxtGridProduto(3): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'Quantidade
        MascTip = "99999999#.####": MascCpo = TxtGridProduto(4): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'Unitario
        MascTip = "99999999#.##": MascCpo = TxtGridProduto(5): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'Total
        MascTip = "99#.##": MascCpo = TxtGridProduto(6): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'Icms
        MascTip = "99999999#.##": MascCpo = TxtGridProduto(7): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'Desconto
        MascTip = "999999#.####": MascCpo = TxtGridProduto(8): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'BaseIcms
        MascTip = "99#.####": MascCpo = TxtGridProduto(9): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'Reducao
        MascTip = "999999#.####": MascCpo = TxtGridProduto(10): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                               'Custo
        SQL = SQL + MSqlStr(Left(TxtGridProduto(1), 4)) + "," + Chr(13)            ' Decreto
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                                     ' BaseIcmsSt
        SQL = SQL + MSqlNum(0) + ")"                                               ' ValorIcmsSt
        AbreTabela.SqlSELECT (SQL)
    End If
    DisplayProduto
    '****************************************************************************************************************************
    TxtGridProduto(0).SetFocus
End Sub
Private Sub DisplayProduto()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Decreto||'-'||VendaEcfItemTmp.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Quantidade AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Unitario AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Icms AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Desconto AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.BaseIcms AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Reducao AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Custo AS " + DBGridProduto.Columns(10).DataField + " " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfItemTmp " + Chr(13)
    SQL = SQL + " ORDER BY VendaEcfItemTmp.Produto "
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridProduto.Close
    TblGridProduto.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProduto.DataSource = TblGridProduto
    If Not (TblGridProduto.EOF) Then TblGridProduto.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    For A = 0 To 10
        TxtGridProduto(A) = ""
    Next A
End Sub
Private Sub DBGridproduto_SelChange(Cancel As Integer)
    For A = 0 To 10
        TxtGridProduto(A) = DBGridProduto.Columns(A)
        MascTip = ""
        If A = 0 Then MascTip = "#####-#"              'Produto
        If A = 3 Then MascTip = "999999#,###"          'Quantidade
        If A = 4 Then MascTip = "999999#,##"           'Unitario
        If A = 5 Then MascTip = "99999999#,##"         'Total
        If A = 6 Then MascTip = "9#,##"                'Icms
        If A = 7 Then MascTip = "99999999#,##"         'Desconto
        If A = 8 Then MascTip = "99999999#,##"         'BaseIcms
        If A = 9 Then MascTip = "99#,####"             'Reducao
        If A = 10 Then MascTip = "99999999#,##"        'Custo
        If MascTip <> "" Then
            MascCpo = TxtGridProduto(A): Mascara: TxtGridProduto(A) = MascRet
        End If
    Next A
End Sub
Private Sub CmdProdutoFirst_Click()
    If Not (TblGridProduto.EOF) Then TblGridProduto.MoveFirst
    CmdProdutoFirst.SetFocus
End Sub
Private Sub CmdProdutoPrevious_Click()
    On Error Resume Next
    If Not TblGridProduto.BOF Then TblGridProduto.MovePrevious
    If DBGridProduto.Row < 0 Then TblGridProduto.MoveFirst
    CmdProdutoPrevious.SetFocus
End Sub
Private Sub CmdProdutoNext_Click()
    If Not TblGridProduto.EOF Then TblGridProduto.MoveNext
    If DBGridProduto.Row < 0 Then TblGridProduto.MoveLast
    CmdProdutoNext.SetFocus
End Sub
Private Sub CmdProdutoLast_Click()
    If Not (TblGridProduto.EOF) Then TblGridProduto.MoveLast
    CmdProdutoLast.SetFocus
End Sub
Private Sub TxtGridProduto_GotFocus(Index As Integer)
    If Index = 0 Then MensStatusBar "[F1]-Grid"
    TxtGridProduto(Index).SelStart = 0
    TxtGridProduto(Index).SelLength = Len(TxtGridProduto(Index))
    TxtGridProduto(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridProduto(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 120 Then Scroll = 120
    ScrollProduto.Value = Scroll
    FraProdutoNavega.Left = -ScrollProduto.Value + 60
    If Index = 4 Then
        UnitarioOld = MVal(TxtGridProduto(Index))
    End If
    FocoIndex = Index
End Sub
Private Sub TxtGridProduto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridProduto(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridProduto(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridProduto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 Then TxtGridProduto(3).SetFocus: FocoIndex = 3: Exit Sub
        If Index >= 9 Then
            CmdProduto(0).SetFocus
            Exit Sub
        Else
            If Index = 0 And TxtGridProduto(0) <> "" Then
                TxtGridProduto(0) = PFormat(TxtGridProduto(0), "#####-#")
                SQL = "SELECT Codigo FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridProduto(0))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If (TblCons.EOF) Then
                    MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção ! ! !"
                    Set TblCons = Nothing
                    For A = 0 To 10: TxtGridProduto(A) = "": Next A
                        TxtGridProduto(0).SetFocus
                        Exit Sub
                    End If
                End If
                If Index = 0 And TxtGridProduto(0) = "" Then
                    TabNavegacao.Tab = 1
                    CmdOkEfetivar(1).SetFocus
                    Exit Sub
                Else
                    SendKeys "{TAB}"
                    Exit Sub
                End If
            End If
        End If
        If Index = 0 Then
            If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
        End If
End Sub
Private Sub TxtGridProduto_LostFocus(Index As Integer)
    TxtGridProduto(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridProduto(0) = "" Then Exit Sub
    '****************************************************************************************************************************
    If TxtEmpresa = "" Then MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": GoSub Limpar: TabNavegacao.Tab = 0: TxtEmpresa.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": GoSub Limpar: TabNavegacao.Tab = 0: TxtTipoMovimento.SetFocus: Exit Sub
    If TxtCfop = "" Then MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": GoSub Limpar: TabNavegacao.Tab = 0: TxtCfop.SetFocus: Exit Sub
    TxtGridProduto(0) = PFormat(TxtGridProduto(0), "#####-#")
    If MascRet = "00000-0" Then Exit Sub
    If Index = 0 And Opcao = "A" Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Decreto||'-'||VendaEcfItemTmp.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Quantidade AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Unitario AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Icms AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Desconto AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.BaseIcms AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Reducao AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Custo AS " + DBGridProduto.Columns(10).DataField + " " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " VendaEcfItemTmp " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " VendaEcfItemTmp.Produto = " + AspTip + TxtGridProduto(0) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            For A = 0 To 10
                If Not (IsNull(TblCons(A))) Then
                    TxtGridProduto(A) = TblCons(A)
                Else
                    TxtGridProduto(A) = ""
                End If
            Next A
        End If
        Set TblCons = Nothing
    End If
    If Len(TxtGridProduto(0)) <> 0 Then
        If Len(TxtGridProduto(0)) = 8 Then
            SQL = "SELECT Codigo FROM CadProduto WHERE Classificacao = " + MSqlStr(TxtGridProduto(0)) + " OR ClassificacaoOld = " + MSqlStr(TxtGridProduto(0))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtGridProduto(0) = TblCons("Codigo")
            Set TblCons = Nothing
        End If
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            SQL = "SELECT Codigo, Nome,Situacao, ConversorUnidade AS Unidade,Decreto,CustoFinal,Tabela FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridProduto(0))
        Else
            SQL = "SELECT Codigo, Nome,Situacao, Unidade AS Unidade,Decreto,CustoFinal,Tabela FROM CadProduto WHERE Codigo= " + MSqlStr(TxtGridProduto(0))
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TxtGridProduto(0) <> TblCons("Codigo") Or TxtGridProduto(0) = "" Then TxtGridProduto(0) = TblCons("Codigo")
        If TxtGridProduto(1) = "" Then TxtGridProduto(1) = "0000-" + TblCons("Nome")
        If TxtGridProduto(2) = "" Then TxtGridProduto(2) = TblCons("Unidade")
        SQL = " SELECT Outra_1 ,Outra_2 FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
        Set TblConsTipoMov = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If MVal(TxtGridProduto(4)) = 0 Then
            If Not (IsNull(TblConsTipoMov("Outra_2"))) Then
                VrUnitario = Int(TblCons("Tabela") * 10000 + 0.9) / 10000
            Else
                VrUnitario = Int(TblCons("CustoFinal") * 10000 + 0.9) / 10000
            End If
            If Not (IsNull(TblConsTipoMov("Outra_1"))) Then
                If MVal(TblConsTipoMov("Outra_1")) <> 0 Then
                    VrUnitario = Int(VrUnitario * MVal(TblConsTipoMov("Outra_1"))) / 100
                End If
            End If
        Else
            VrUnitario = MVal(TxtGridProduto(4))
        End If
        '************************************************************************************************************************
        Set TblConsTipoMov = Nothing
        VrTotal = MVal(TxtGridProduto(3)) * VrUnitario
        MascTip = "9999999#.##": MascCpo = VrUnitario: Mascara
        If Index = 3 Or Index = 4 Or Index = 5 Then
            If Index = 4 Then
                If MVal(TxtGridProduto(4)) = 0 Then TxtGridProduto(4) = MascRet
                If UnitarioOld <> MVal(TxtGridProduto(Index)) Then
                    Msg = MsgBox("Deseja assumir este unitário ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
                    If Msg = vbYes Then
                        NewTotal = MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))
                        MascTip = "9999999#,##": MascCpo = NewTotal: Mascara
                        TxtGridProduto(5) = MascRet
                        TxtGridProduto(8) = ""
                        TxtGridProduto(6).SetFocus
                        GoTo 1000
                    End If
                End If
            End If
            If Index = 3 Or Index = 5 Then
                MascTip = "9999999#,##": MascCpo = VrTotal: Mascara
                If MVal(TxtGridProduto(5)) = 0 Then TxtGridProduto(5) = MascRet
                If MVal(TxtGridProduto(5)) <> 0 Then
                    VrUnitarioNew = Int(MVal(TxtGridProduto(5)) / MVal(TxtGridProduto(3)) * 100 + 0.99) / 100
                    MascTip = "9999999#.##": MascCpo = VrUnitarioNew: Mascara
                    TxtGridProduto(4) = MascRet
                    VrDesconto = VrTotal - (MVal(TxtGridProduto(3)) * VrUnitarioNew)
                    MascTip = "9999999#.##": MascCpo = VrDesconto: Mascara
                    TxtGridProduto(7) = MascRet
                End If
            End If
        End If
1000
        If Index = 0 Or Index = 5 Then
            '************************************************************************************************************************
            ChaveDecr = Vinculo_Departamento(TxtGridProduto(0), TxtData, Right(LblEmpresaDescricao, 2), TxtCfop)
            DecretoCodigo = Left(ChaveDecr, 4)
            '************************************************************************************************************************
            TipoSTrib = Vinculo_ProdutoSTrib(TxtGridProduto(0), TxtData, False, False, True, False)
            '************************************************************************************************************************
            If TipoSTrib <> "ST" Then
                Chave = ChaveDecr
            Else
                If Right(TxtCfop, 3) = "152" Then
                    Chave = DecretoCodigo + "-" + Right(LblEmpresaDescricao, 2) + "-" + Left(TxtCfop, 1) + "409"
                Else
                    Chave = DecretoCodigo + "-" + Right(LblEmpresaDescricao, 2) + "-" + Left(TxtCfop, 1) + "411"
                End If
            End If
            '************************************************************************************************************************
            Set TblCons = Nothing
            '************************************************************************************************************************
            TxtGridProduto(1) = DecretoCodigo + "-" + Mid(TxtGridProduto(1), 6)
            SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If TblConsDecreto.EOF Then
                MsgBox "Departamentos Fiscais/Decretos" + Chr(13) + Chr(13) + "        Não Cadastrado" + Chr(13) + Chr(13) + "CHAVE : " + Chave, vbCritical, "Atenção ! ! !"
                For A = 0 To 10: TxtGridProduto(A) = "": Next A
                    TxtGridProduto(0).SetFocus
                    Exit Sub
                Else
                    Icms = TblConsDecreto("IcmsAliquota")
                    BasedeCalculoIcms = TblConsDecreto("IcmsBase")
                    BasedeCalculoIpi = TblConsDecreto("IpiBase")
                End If
                If AliquotaPadrao <> 0 And Icms <> 0 Then Icms = AliquotaPadrao                          ' EMPRESA SAÍDA - EPP MICROEMPRESA
                TxtGridProduto(6) = Icms                                                                  'Icms
                If MVal(TxtGridProduto(8)) = 0 Then
                    TxtGridProduto(8) = Val(Replace(TxtGridProduto(5), ",", ".")) * BasedeCalculoIcms / 100  'BaseIcms
                End If
                TxtGridProduto(9) = 100 - BasedeCalculoIcms                                              'Reducao
                Set TblConsDepartamento = Nothing
            End If
        End If
        If MVal(TxtGridProduto(9)) < 0 Then TxtGridProduto(9) = "0"
        For A = 0 To 10
            MascTip = ""
            If A = 0 Then MascTip = "#####-#"              'Produto
            If A = 3 Then MascTip = "999999#,###"          'Quantidade
            If A = 4 Then MascTip = "99999#,##"            'Unitario
            If A = 5 Then MascTip = "99999999#,##"         'Total
            If A = 6 Then MascTip = "9#,##"                'Icms
            If A = 7 Then MascTip = "99999999#,##"         'Desconto
            If A = 8 Then MascTip = "99999999#,##"         'BaseIcms
            If A = 9 Then MascTip = "99#,####"             'Reducao
            If A = 10 Then MascTip = "99999999#,##"        'Custo
            If MascTip <> "" Then
                MascCpo = TxtGridProduto(A): Mascara: TxtGridProduto(A) = MascRet
            End If
        Next A
        '************************************************************************************************************************
        '************************************************************************************************************************
        TxtGridProduto(FocoIndex).SelStart = 0
        TxtGridProduto(FocoIndex).SelLength = Len(TxtGridProduto(FocoIndex))
        TxtGridProduto(FocoIndex).BackColor = &H80000016
        '************************************************************************************************************************
        '************************************************************************************************************************
        If Len(TxtGridProduto(Index)) <> 0 Then
            If Index = 6 Then
                If Val(Replace(TxtGridProduto(Index), ",", ".")) > 25 Then
                    MsgBox "Percentual Inválido", vbExclamation, "Atenção ! ! !"
                    TxtGridProduto(Index).SetFocus
                    Exit Sub
                End If
                If Index = 6 And MVal(Index) <> 0 Then
                    If MVal(TxtGridProduto(8)) = 0 Then TxtGridProduto(8) = MVal(TxtGridProduto(5)) * (1 - MVal(TxtGridProduto(7)) / 100)
                End If
            End If
            If Index = 7 Then
                If MVal(TxtGridProduto(7)) > MVal(TxtGridProduto(5)) Then
                    MsgBox "Valor da Desconto invalido", vbExclamation, "Atenção ! ! !"
                    TxtGridProduto(Index).SetFocus
                    Exit Sub
                End If
                If MVal(TxtGridProduto(7)) > MVal(TxtGridProduto(5)) * 0.5 Then
                    MsgBox "Valor da Desconto superior a 50%", vbExclamation, "Atenção ! ! !"
                End If
            End If
            If Index = 8 Then
                If MVal(TxtGridProduto(8)) > MVal(TxtGridProduto(5)) Then
                    MsgBox "Valor da Base superior ao Total", vbExclamation, "Atenção ! ! !"
                    'TxtGridProduto(Index).SetFocus
                    'Exit Sub
                End If
            End If
        End If
        Exit Sub
Limpar:
        For A = 0 To 10
            TxtGridProduto(A) = ""
        Next A
        Return
End Sub
Private Sub AjustarCalculos()
    Opcao = "A"
    SQL = "SELECT Registro FROM VendaEcf WHERE ConferidoOk = " + AspTip + "T" + AspTip + " ORDER BY Registro"
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaEcf.EOF) Then
        TblVendaEcf.MoveFirst
        While Not (TblVendaEcf.EOF)
            Ler_Tabela
            '********************************************************************************************************************
            TabNavegacao.Tab = 0
            If TxtIcms = "" Then TxtIcms = "0"
            If TxtCancelado = "" Then TxtCancelado = "0"
            If TxtDesconto = "" Then TxtDesconto = "0"
            If TxtDescontoRateio = "" Then TxtDescontoRateio = "0"
            If TxtBaseIcms = "" Then TxtBaseIcms = "0"
            If TxtBaseIcmsSt = "" Then TxtBaseIcmsSt = "0"
            If TxtIcmsST = "" Then TxtIcmsST = "0"
            If TxtValorContabil = "" Then TxtValorContabil = "0"
            If TxtValorTotal = "" Then TxtValorTotal = "0"
            If TxtAssociado = "" Then TxtAssociado = "0000": DescricaoAssociado
            If TxtComissao = "" Then TxtComissao = "0"
            If TxtValorGlobal = "" Then TxtValorGlobal = "0"
            '********************************************************************************************************************
            TxtConferidoOk = "X"
            DoEvents
            '********************************************************************************************************************
            Opcao = "A"
            Gravar.Caption = "&Alterar"
            '********************************************************************************************************************
            Calcular
            Gravar_Tabela
            '********************************************************************************************************************
            TblVendaEcf.MoveNext
        Wend
        Set TblVendaEcf = Nothing
        Exit Sub
    End If
    Set TblVendaEcf = Nothing
End Sub
Private Sub Calcular()
    CalcularFiscais
    Screen.MousePointer = vbHourglass
    TotalIpi = 0
    TotalSegFrete = 0
    TotalDesconto = 0
    TotalBaseIpi = 0
    TotalBaseIcms = 0
    TotalValorContabil = 0
    TotalValorTotal = 0
    TotalPesoLiquido = 0
    TotalPesoBruto = 0
    TotalVolume = 0
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Decreto||'-'||VendaEcfItemTmp.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Quantidade AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Unitario AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Icms AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Desconto AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.BaseIcms AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Reducao AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfItemTmp.Custo AS " + DBGridProduto.Columns(10).DataField + " " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfItemTmp"
    SQL = SQL + " ORDER BY VendaEcfItemTmp.Produto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            TotalValorContabil = TotalValorContabil + TblCons("Total")
            TotalIcms = TotalIcms + Int(TblCons("BaseIcms") * TblCons("Icms") + 0.5) / 100
            TotalDesconto = TotalDesconto + TblCons("Desconto")
            TotalValorContabil = TotalValorContabil - TblCons("Desconto")
            TotalBaseIcms = TotalBaseIcms + TblCons("BaseIcms")
            TotalValorTotal = TotalValorTotal + TblCons("Total") - TblCons("Desconto")
            TblCons.MoveNext
        Wend
        If TotalValorTotal <> 0 Then
            PerDesconto = 0
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '****************************************************************************************************************
                'C U S T O
                '****************************************************************************************************************
                SQL = " SELECT CreditoIcms, DebitoIpi, PesoLiquido, PesoBruto,Capacidade FROM CadProduto WHERE Codigo =  " + MSqlStr(TblCons("Produto"))
                Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                If Not (TblConsPro.EOF) Then
                    '************************************************************************************************************
                    Custo = TblCons("Unitario")
                    Custo = Custo - TblCons("Unitario") * PerDesconto
                    If Not (IsNull(TblConsPro("CreditoIcms"))) Then
                        If TblConsPro("CreditoIcms") = "X" Then
                            Custo = Custo - TblCons("BaseIcms") * TblCons("Icms") / 100
                        End If
                    End If
                    Set TblConsPro = Nothing
                    If Custo <> TblCons("Custo") Then
                        SQL = "UPDATE VendaEcfItemTmp SET "
                        MascTip = "999999999999#.####": MascCpo = Custo: Mascara
                        SQL = SQL + " Custo = " + MSqlStr(MascRet)
                        SQL = SQL + " WHERE "
                        SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
                TblCons.MoveNext
            Wend
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If TblWorkEmp("Empresa") > "50" Then TotalValorContabil = 0
    '****************************************************************************************************************************
    'D E S C O N T O    I C M S
    '****************************************************************************************************************************
    If OrgaoPublico = True Then
        TotalDesconto = TotalDesconto + TotalIcms
        TotalValorContabil = TotalValorContabil + TotalIcms
        TotalValorTotal = TotalValorTotal - TotalIcms
    End If
    '****************************************************************************************************************************
    TotalValorContabil = TotalValorContabil
    TotalValorTotal = TotalValorTotal + MVal(TxtCancelado)
    '****************************************************************************************************************************
    MascTip = "999999999999#,##": MascCpo = MStr(TotalDesconto): Mascara: TxtDesconto = MascRet
    MascTip = "999999999999#,##": MascCpo = MStr(TotalValorContabil): Mascara: TxtValorContabil = MascRet
    MascTip = "999999999999#,##": MascCpo = MStr(TotalValorTotal): Mascara: TxtValorTotal = MascRet
    '****************************************************************************************************************************
    CalcularFiscais
    '****************************************************************************************************************************
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        TotalValorContabil = TotalValorContabil + MVal(TxtDesconto)
        TotalValorTotal = TotalValorTotal + MVal(TxtDesconto)
        '************************************************************************************************************************
        MascTip = "999999999999#,##": MascCpo = MStr(TotalDesconto): Mascara: TxtDesconto = MascRet
        MascTip = "999999999999#,##": MascCpo = MStr(TotalValorContabil): Mascara: TxtValorContabil = MascRet
        MascTip = "999999999999#,##": MascCpo = MStr(TotalValorTotal): Mascara: TxtValorTotal = MascRet
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CalcularFiscais()
    Dim CfopBase As String
    Dim Chave(200) As String
    Dim BaseContabil(200) As Double
    Dim IcmsBase(200) As Double
    Dim IcmsValor(200) As Double
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfFiscaisTmp " + Chr(13)
    On Error Resume Next
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    If TxtEmpresa <= "50" Then
        Cfop = TxtCfop
        '************************************************************************************************************************
        If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
            Cfop = TxtCfop
        Else
            If TxtTipoMovimento = "001" Then Cfop = Left(TxtCfop, 1) + "102"
        End If
        '************************************************************************************************************************
        'AJUSTAR ALIQUOTAS
        '************************************************************************************************************************
        SQL = "SELECT * FROM VendaEcfItemTmp ORDER BY Total"
        Set TblConsProdutoItem = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        OkkBase = False
        '************************************************************************************************************************
        TotalBaseCalculoIcms = 0
        TotalIcms = 0
        TotalBaseCalculoST = 0
        TotalProdutos = 0
        '************************************************************************************************************************
        'ACESSORIO + Desconto ICMS
        '************************************************************************************************************************
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            PerDesc = 1
        Else
            If (MVal(TxtValorContabil) + MVal(TxtDesconto)) <> 0 Then
                PerDesc = 1 - (MVal(TxtDesconto) / (MVal(TxtValorContabil) + MVal(TxtDesconto)))
            Else
                PerDesc = 1
            End If
            '********************************************************************************************************************
            QtdItem = PSqlCount(SQL)
            TotalDesconto = 0
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        If Not (TblConsProdutoItem.EOF) Then
            TblConsProdutoItem.MoveFirst
            While Not (TblConsProdutoItem.EOF)
                '****************************************************************************************************************
                '********************************* PRODUTO **********************************************************************
                '****************************************************************************************************************
                SQL = "SELECT Situacao, Decreto,VendaME FROM CadProduto WHERE Codigo = " + MSqlStr(TblConsProdutoItem("Produto"))
                Set TblConsProduto = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(TblConsProduto("Situacao"))
                Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                TipoSTrib = TblConsLivSTributaria("Tipo")
                '****************************************************************************************************************
                SQL = "SELECT Codigo FROM CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE Vinculo <> Codigo" + Chr(13)
                SQL = SQL + " AND   Vinculo = " + MSqlStr(TxtTipoMovimento) + Chr(13)
                SQL = SQL + " AND   Situacao = " + AspTip + TipoSTrib + AspTip
                Set TblConsTipoMovimento = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTipoMovimento.EOF) Then
                    TipoMovimento = TblConsTipoMovimento("Codigo")
                Else
                    TipoMovimento = TxtTipoMovimento
                End If
                Set TblConsTipoMovimento = Nothing
                '****************************************************************************************************************
                If TipoSTrib <> "ST" Then
                    ChaveDecr = TblConsProduto("Decreto") + "-" + UF + "-" + TxtCfop
                Else
                    If Right(TxtCfop, 3) = "102" Or Right(TxtCfop, 3) = "929" Then
                        ChaveDecr = TblConsProduto("Decreto") + "-" + UF + "-" + Left(TxtCfop, 1) + "405"
                    End If
                End If
                SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + AspTip + ChaveDecr + AspTip
                Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsDecreto.EOF) Then
                    Ipi = TblConsDecreto("IpiAliquota")
                    Icms = TblConsDecreto("IcmsAliquota")
                    If AliquotaPadrao <> 0 And Icms <> 0 Then Icms = AliquotaPadrao                          ' EMPRESA SAÍDA - EPP MICROEMPRESA
                    BasedeCalculoIcms = TblConsProdutoItem("Total") * TblConsDecreto("IcmsBase") / 100
                    BasedeCalculoIpi = TblConsProdutoItem("Total") * TblConsDecreto("IpiBase") / 100
                    BasedeCalculoIpi = Int(BasedeCalculoIpi * 100 + 0.5) / 100
                    Reducao = 100 - TblConsDecreto("IcmsBase")
                Else
                   Me.Hide
                   Ms = "Não Cadastrado O DECRETO" + Chr(13) + Chr(13) + "         " + ChaveDecr + Chr(13) + Chr(13) + "CALCULOS FISCAIS INCORRETO."
                   MsgBox UCase(Ms), vbCritical, "Atenção !!!"
                   Me.Show: DoEvents
                   Exit Sub
                End If
                '****************************************************************************************************************
                'NAO CALCULA REDUÇÃO
                '****************************************************************************************************************
                If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
                    If Reducao <> 0 And Not (IsNull(TblConsProduto("VendaME"))) Then
                        Icms = Icms
                        Reducao = 0
                        BasedeCalculoIcms = TblConsProdutoItem("Total")
                    End If
                    If Reducao <> 0 And (IsNull(TblConsProduto("VendaME"))) Then
                        Icms = Int(Icms * (1 - Reducao / 100))
                        Reducao = 0
                        BasedeCalculoIcms = TblConsProdutoItem("Total")
                    End If
                Else
                    If Reducao <> 0 Then                         ' VAREJO NÃO ANALISA O PRODUTO
                    Icms = Int(Icms * (1 - Reducao / 100))
                    Reducao = 0
                    BasedeCalculoIcms = TblConsProdutoItem("Total")
                End If
            End If
            '********************************************************************************************************************
            OKK = False
            If TblConsProdutoItem("Icms") <> Icms Then OKK = True: OkkBase = True
            If IsNull(TblConsProdutoItem("BaseIcms")) Then OKK = True: OkkBase = True
            If TblConsProdutoItem("BaseIcms") <> BasedeCalculoIcms Then OKK = True: OkkBase = True
            If IsNull(TblConsProdutoItem("Reducao")) Then OKK = True: OkkBase = True
            If TblConsProdutoItem("Reducao") <> Reducao Then OKK = True: OkkBase = True
            If OKK = True Then
                SQL = "UPDATE  VendaEcfItemTmp SET "
                SQL = SQL + " Icms = " + MSqlNum(Icms) + ", "
                SQL = SQL + " BaseIcms = " + MSqlNum(BasedeCalculoIcms) + ", "
                SQL = SQL + " Reducao = " + MSqlNum(Reducao)
                SQL = SQL + " WHERE "
                SQL = SQL + " Produto = " + MSqlStr(TblConsProdutoItem("Produto"))
                AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            MascTip = "9#.##": MascCpo = MStr(Icms): Mascara: Aliq = MascRet
            CfopBase = Cfop
            If TipoSTrib = "ST" And Right(CfopBase, 3) = "102" Then CfopBase = Left(CfopBase, 1) + "405"
            TipoTributario = TblConsDecreto("IcmsSituacao")
            If MVal(Reducao) > 0 And MVal(Reducao) < 100 And Left(TipoTributario, 1) <> "R" Then TipoTributario = "RI"
            ChBase = TipoMovimento + " " + CfopBase + " " + " " + Aliq + " " + TblConsProduto("Decreto") + " " + TipoTributario
            For A = 1 To 199
                If Chave(A) = TipoMovimento + " " + CfopBase + " " + " " + Aliq + " " + TblConsProduto("Decreto") + " " + TipoTributario Then GoTo 1000
                If Chave(A) = "" Then Exit For
            Next A
            Chave(A) = TipoMovimento + " " + CfopBase + " " + " " + Aliq + " " + TblConsProduto("Decreto") + " " + TipoTributario
1000
            ChavePos = A
            '********************************************************************************************************************
            If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                BaseContabil(ChavePos) = BaseContabil(ChavePos) + MVal(Int(TblConsProdutoItem("Total") * PerDesc * 100)) / 100
                IcmsBase(ChavePos) = IcmsBase(ChavePos) + MVal(Int(TblConsProdutoItem("BaseIcms") * PerDesc * 100)) / 100
                If TipoSTrib = "ST" Then IcmsBase(ChavePos) = 0
                IcmsValor(ChavePos) = IcmsValor(ChavePos) + MVal(Int(TblConsProdutoItem("BaseIcms") * PerDesc * Aliq)) / 100
            Else
                Desconto = TblConsProdutoItem("BaseIcms") - (Int(TblConsProdutoItem("BaseIcms") * PerDesc * 100)) / 100
                QtdItem = QtdItem - 1
                If QtdItem <> 0 Then
                    TotalDesconto = TotalDesconto + Desconto
                Else
                    Desconto = MVal(TxtDesconto) - TotalDesconto
                End If
                BaseContabil(ChavePos) = BaseContabil(ChavePos) + MVal(TblConsProdutoItem("Total") - Desconto)
                IcmsBase(ChavePos) = IcmsBase(ChavePos) + MVal(TblConsProdutoItem("BaseIcms") - Desconto)
                If TipoSTrib = "ST" Then IcmsBase(ChavePos) = 0
                IcmsValor(ChavePos) = IcmsValor(ChavePos) + Int(MVal(TblConsProdutoItem("Total")) - Desconto) * Aliq / 100
            End If
            '********************************************************************************************************************
            Set TblConsDecreto = Nothing
            Set TblConsLivSTributaria = Nothing
            Set TblConsProduto = Nothing
            '********************************************************************************************************************
            TblConsProdutoItem.MoveNext
        Wend
    End If
    Set TblConsProdutoItem = Nothing
    '****************************************************************************************************************************
    If OkkBase = True Then
        DisplayProduto
    End If
    '****************************************************************************************************************************
    TotalContabil = MVal(TxtValorContabil)
    TotalBaseIcms = 0
    TotalValorIcms = 0
    For A = 0 To 200
        If Chave(A) <> "" Then
            TotalBaseIcms = TotalBaseIcms + IcmsBase(A)
            TotalValorIcms = TotalValorIcms + IcmsValor(A)
            Aliquota = Val(Mid(Chave(A), 11, 5))
            Decreto = Mid(Chave(A), 17, 4)
            TipoMovimento = Mid(Chave(A), 1, 3)
            Cfop = Mid(Chave(A), 5, 4)
            Tipo = Mid(Chave(A), 22, 2)
            '********************************************************************************************************************
            VrIcmsBase = 0
            VrIcmsSt = 0
            VrIcmsIsento = 0
            VrIcmsOutras = 0
            VrIpiBase = 0
            VrIpiOutras = 0
            VrIpiCredito = 0
            If Tipo = "ST" Then
                VrIcmsSt = BaseContabil(A)
                VrIcmsOutras = BaseContabil(A)
                TotalBaseCalculoST = TotalBaseCalculoST + BaseContabil(A)
            End If
            If Tipo = "RI" Then
                VrIcmsIsento = BaseContabil(A) - IcmsBase(A)
            End If
            If Tipo = "DF" Then
                VrIcmsIsento = BaseContabil(A) - IcmsBase(A)
            End If
            VrIcmsBase = IcmsBase(A)
            If Aliquota = 0 And Tipo <> "ST" And Tipo <> "DF" Then VrIcmsIsento = IcmsBase(A)
            If Tipo = "IS" Then
                VrIcmsIsento = BaseContabil(A)
                VrIcmsBase = 0
            End If
            '********************************************************************************************************************
            If Tipo = "OU" Then
                VrIcmsOutras = BaseContabil(A)
                VrIcmsIsento = 0
                VrIcmsBase = 0
            End If
            '********************************************************************************************************************
            TotalContabil = Round(TotalContabil, 2)
            VrIcmsBase = Round(VrIcmsBase, 2)
            VrIcmsIsento = Round(VrIcmsIsento, 2)
            VrIcmsOutras = Round(VrIcmsOutras, 2)
            '********************************************************************************************************************
            If Tipo = "ST" Then
                VrIcmsSt = VrIcmsIsento + VrIcmsOutras
            End If
            '********************************************************************************************************************
            'TotalIcms = TotalIcms + Int(VrIcmsBase * Aliquota + 0.5) / 100  ' COM ARREDONDAMENTO
            TotalIcms = TotalIcms + Int(VrIcmsBase * Aliquota) / 100        ' SEM ARREDONDAMENTO
            '********************************************************************************************************************
            TotalBaseCalculoIcms = TotalBaseCalculoIcms + VrIcmsBase
            '********************************************************************************************************************
            SQL = "INSERT INTO VendaEcfFiscaisTmp (" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "TipoMovimento," + Chr(13)
            SQL = SQL + "Cfop," + Chr(13)
            SQL = SQL + "Aliquota," + Chr(13)
            SQL = SQL + "Decreto," + Chr(13)
            SQL = SQL + "IcmsBase," + Chr(13)
            SQL = SQL + "IcmsSt," + Chr(13)
            SQL = SQL + "IcmsIsento," + Chr(13)
            SQL = SQL + "IcmsOutras," + Chr(13)
            SQL = SQL + "IpiBase," + Chr(13)
            SQL = SQL + "IpiIsento," + Chr(13)
            SQL = SQL + "IpiOutras," + Chr(13)
            SQL = SQL + "IpiCredito )" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)
            SQL = SQL + MSqlStr(Cfop) + "," + Chr(13)
            MascTip = "99#.###": MascCpo = Aliquota: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            SQL = SQL + AspTip + Decreto + AspTip + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIcmsBase: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIcmsSt: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIcmsIsento: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIcmsOutras: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIpiBase: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIpiIsento: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIpiOutras: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "9999999#.##": MascCpo = VrIpiCredito: Mascara
            SQL = SQL + MSqlStr(MascRet) + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '****************************************************************************************************************************
    'CANCELAMENTO
    '****************************************************************************************************************************
    If MVal(TxtCancelado) <> 0 Then
        SQL = "INSERT INTO VendaEcfFiscaisTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Aliquota," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IcmsBase," + Chr(13)
        SQL = SQL + "IcmsSt," + Chr(13)
        SQL = SQL + "IcmsIsento," + Chr(13)
        SQL = SQL + "IcmsOutras," + Chr(13)
        SQL = SQL + "IpiBase," + Chr(13)
        SQL = SQL + "IpiIsento," + Chr(13)
        SQL = SQL + "IpiOutras," + Chr(13)
        SQL = SQL + "IpiCredito )" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
        SQL = SQL + AspTip + "179" + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "5102" + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlStr("0000") + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        MascTip = "9999999#.##": MascCpo = TxtCancelado: Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + MSqlStr("0") + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.TipoMovimento " + DBGridFiscais.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.Cfop " + DBGridFiscais.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.Aliquota " + DBGridFiscais.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.Decreto " + DBGridFiscais.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsBase " + DBGridFiscais.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsSt AS " + DBGridFiscais.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsIsento AS " + DBGridFiscais.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsOutras AS " + DBGridFiscais.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiBase AS " + DBGridFiscais.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiIsento AS " + DBGridFiscais.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiOutras AS " + DBGridFiscais.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiCredito AS " + DBGridFiscais.Columns(11).DataField + "  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp  " + Chr(13)
    SQL = SQL + " ORDER BY VendaEcfFiscaisTmp.Aliquota "
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridFiscais.Close
    TblGridFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFiscais.DataSource = TblGridFiscais
    If Not (TblGridFiscais.EOF) Then TblGridFiscais.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
End If
 TxtIcms = PFormat(TotalIcms, "999999999999#,##")
TxtBaseIcms = PFormat(TotalBaseCalculoIcms, "999999999999#,##")
MascTip = "999999999999#,##": MascCpo = TotalBaseCalculoST: Mascara: TxtBaseIcmsSt = MascRet
MascTip = "999999999999#,##": MascCpo = TotalCalculoST: Mascara: TxtIcmsST = MascRet
End Sub
'*********************************************************************************************************************************
'************************************************** FISCAIS **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiscais_GotFocus(Index As Integer)
    ScrollFiscais.Value = 0
    FraFiscaisNavega.Left = 0
End Sub
Private Sub CmdFiscais_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdFiscais_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        CmdOkEfetivar(2).SetFocus
    End If
    If KeyAscii = 13 Then CmdFiscais(Index).SetFocus
End Sub
Private Sub CmdFiscais_Click(Index As Integer)
    If TxtGridFiscais(0) = "" Then
        TxtGridFiscais(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfFiscaisTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "TipoMovimento = " + AspTip + TxtGridFiscais(0) + AspTip
    SQL = SQL + "AND " + Chr(13)
    SQL = SQL + "Cfop = " + AspTip + TxtGridFiscais(1) + AspTip
    SQL = SQL + "AND " + Chr(13)
    SQL = SQL + "Aliquota = " + MSqlNum(TxtGridFiscais(2))
    SQL = SQL + "AND " + Chr(13)
    SQL = SQL + "Decreto = " + AspTip + TxtGridFiscais(3) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaEcfFiscaisTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Aliquota," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IcmsBase," + Chr(13)
        SQL = SQL + "IcmsST," + Chr(13)
        SQL = SQL + "IcmsIsento," + Chr(13)
        SQL = SQL + "IcmsOutras," + Chr(13)
        SQL = SQL + "IpiBase," + Chr(13)
        SQL = SQL + "IpiIsento," + Chr(13)
        SQL = SQL + "IpiOutras," + Chr(13)
        SQL = SQL + "IpiCredito )" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                         'Registro
        MascTip = "###": MascCpo = TxtGridFiscais(0): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'TipoMovimento
        MascTip = "####": MascCpo = TxtGridFiscais(1): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'Cfop
        MascTip = "99#.###": MascCpo = TxtGridFiscais(2): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'Aliquota
        MascTip = "####": MascCpo = TxtGridFiscais(3): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'Decreto
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(4): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'IcmsBase
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(5): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'IcmsST
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(6): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'IcmsIsento
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(7): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'IcmsOutras
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(8): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'IpiBase
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(9): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'IpiIsento
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(10): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                                'IpiOutras
        MascTip = "9999999#.##": MascCpo = TxtGridFiscais(11): Mascara
        SQL = SQL + MSqlStr(MascRet) + ")"                                          'IpiCredito
        AbreTabela.SqlSELECT (SQL)
    End If
    DisplayFiscais
    TxtGridFiscais(0).SetFocus
End Sub
Private Sub DisplayFiscais()
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.TipoMovimento " + DBGridFiscais.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.Cfop " + DBGridFiscais.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.Aliquota " + DBGridFiscais.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.Decreto " + DBGridFiscais.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsBase " + DBGridFiscais.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsSt AS " + DBGridFiscais.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsIsento AS " + DBGridFiscais.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IcmsOutras AS " + DBGridFiscais.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiBase AS " + DBGridFiscais.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiIsento AS " + DBGridFiscais.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiOutras AS " + DBGridFiscais.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp.IpiCredito AS " + DBGridFiscais.Columns(11).DataField + "  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfFiscaisTmp  " + Chr(13)
    SQL = SQL + " ORDER BY VendaEcfFiscaisTmp.Aliquota,Decreto "
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridFiscais.Close
    TblGridFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFiscais.DataSource = TblGridFiscais
    TblGridFiscais.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    For A = 0 To 10
        TxtGridFiscais(A) = ""
    Next A
End Sub
Private Sub CmdFiscaisFirst_Click()
    If Not (TblGridFiscais.EOF) Then TblGridFiscais.MoveFirst
    CmdFiscaisFirst.SetFocus
End Sub
Private Sub CmdFiscaisPrevious_Click()
    On Error Resume Next
    If Not TblGridFiscais.BOF Then TblGridFiscais.MovePrevious
    If DBGridFiscais.Row < 0 Then TblGridFiscais.MoveFirst
    CmdFiscaisPrevious.SetFocus
End Sub
Private Sub CmdFiscaisNext_Click()
    If Not TblGridFiscais.EOF Then TblGridFiscais.MoveNext
    If DBGridFiscais.Row < 0 Then TblGridFiscais.MoveLast
    CmdFiscaisNext.SetFocus
End Sub
Private Sub CmdFiscaisLast_Click()
    If Not (TblGridFiscais.EOF) Then TblGridFiscais.MoveLast
    CmdFiscaisLast.SetFocus
End Sub
Private Sub DBGridFiscais_DblClick()
    If DBGridFiscais.Col = 0 Then
        SQL = "SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + AspTip + DBGridFiscais.Columns(0) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MsgBox TblCons("Nome"), vbExclamation, "Atenção  ! ! !"
        Set TblCons = Nothing
    End If
    If DBGridFiscais.Col = 1 Then
        SQL = "SELECT Nome FROM LivCfop WHERE Codigo = " + AspTip + DBGridFiscais.Columns(1) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MsgBox TblCons("Nome"), vbExclamation, "Atenção  ! ! !"
        Set TblCons = Nothing
    End If
End Sub
Private Sub DBGridFiscais_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 10
        TxtGridFiscais(A) = DBGridFiscais.Columns(A)
    Next A
End Sub
Private Sub TxtGridFiscais_GotFocus(Index As Integer)
    If Index = 0 Or Index = 1 Or Index = 3 Then MensStatusBar "[F1]-Grid"
    TxtGridFiscais(Index).SelStart = 0
    TxtGridFiscais(Index).SelLength = Len(TxtGridFiscais(Index))
    TxtGridFiscais(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridFiscais(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 120 Then Scroll = 120
    ScrollFiscais.Value = Scroll
    FraFiscaisNavega.Left = -ScrollFiscais.Value
End Sub
Private Sub TxtGridFiscais_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If Index = 0 Or Index = 1 Or Index = 3 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridFiscais(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridFiscais(Index)
            If Index = 0 Then FrmGridCadTipoMovimento.Show
            If Index = 1 Then FrmGridLivCFOP.Show
            If Index = 2 Then FrmGridLivDepartamento.Show
        End If
    End If
End Sub
Private Sub TxtGridFiscais_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 12 Then
            CmdFiscais(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridFiscais_LostFocus(Index As Integer)
    TxtGridFiscais(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridFiscais(0) = "" And FocoPoint = False Then
        On Error Resume Next
        CmdOkEfetivar(4).SetFocus
        Exit Sub
    End If
    If Len(TxtGridFiscais(Index)) <> 0 Then
        MascTip = ""
        For A = 1 To 10
            If A = 0 Then MascTip = "###"                  'TipoMovimento
            If A = 1 Then MascTip = "####"                 'Cfop
            If A = 2 Then MascTip = "9#,##"                'Aliquota
            If A = 3 Then MascTip = "####"                 'Decreto
            If A = 4 Then MascTip = "99999999#,##"         'IcmsBase
            If A = 5 Then MascTip = "99999999#,##"         'Desconto
            If A = 6 Then MascTip = "99999999#,##"         'IcmsIsento
            If A = 7 Then MascTip = "99999999#,##"         'IcmsOutras
            If A = 8 Then MascTip = "99999999#,##"         'IpiBase
            If A = 9 Then MascTip = "99999999#,##"         'IpiIsento
            If A = 10 Then MascTip = "99999999#,##"        'IpiOutras
            If A = 12 Then MascTip = "99999999#,##"        'IpiCredito
            If MascTip <> "" Then
                MascCpo = TxtGridFiscais(A): Mascara: TxtGridFiscais(A) = MascRet
            End If
        Next A
        If Index = 3 Then
            MascCpo = TxtGridFiscais(Index): Mascara
            SQL = "SELECT * FROM VendaEcfFiscaisTmp "
            SQL = SQL + " WHERE "
            SQL = SQL + " TipoMovimento = " + AspTip + TxtGridFiscais(0) + AspTip
            SQL = SQL + " AND "
            SQL = SQL + " Cfop = " + AspTip + TxtGridFiscais(1) + AspTip
            SQL = SQL + " AND "
            SQL = SQL + " Aliquota = " + MSqlNum(TxtGridFiscais(2))
            SQL = SQL + " AND "
            SQL = SQL + " Decreto = " + AspTip + TxtGridFiscais(3) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 1 To 10
                    If (IsNull(TblCons(A + 1))) Then
                        TxtGridFiscais(A) = ""
                    End If
                Next A
            End If
        End If
        If Index >= 4 And Index <= 11 Then
            MascTip = "99999999#,##": MascCpo = TxtGridFiscais(Index): Mascara: TxtGridFiscais(Index) = MascRet
        End If
    End If
End Sub
Private Sub ImportarEcf()
    Desativa_Botao
    Desativa_Campos
    Me.Hide
    Msg = MsgBox("Deseja importar a Movimentação das Vendas das EcfS ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbYes Then
        ImportarEcfDias
    Else
        Limpa_Campos
        Ativa_Botao
    End If
End Sub
Private Sub ImportarEcfDias()
    MascTip = "##/##/####": MascCpo = Format(CDate(TblWorkEmp("Data")), "DDMMYY"): Mascara
    SQL = "SELECT Count(*) FROM VendaEcf"
    SQL = SQL + " WHERE Data = " + MascRetSql
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        MsgBox "Existem " + CStr(TblCons(0)) + " Lançamentos nesta data" + Chr(13) + Chr(13) + "Impossivel carregar novamente ...", vbExclamation, "Atenção  ! ! !"
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    DatBase = Format(CDate(TblWorkEmp("Data")), "DDMMYY")
    '****************************************************************************************************************************
    Msg = MsgBox("Confirme a importação da Movimentação das Vendas das EcfS" + Chr(13) + Chr(13) + "         Empresa : " + TblWorkEmp("Empresa") + "      -       " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + "  ????", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then Unload Me: Exit Sub
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Arq = "C:\Linner\ImpEcf.Txt"
    '****************************************************************************************************************************
    If Not (ArquivExiste(Arq)) Then Exit Sub
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then
        '************************************************************************************************************************
        Arquivo.BeginTrans
        '************************************************************************************************************************
        On Error GoTo 0
        '************************************************************************************************************************
        'RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
        '************************************************************************************************************************
        Open Arq For Input As #1
        '************************************************************************************************************************
        Dim Cancelado(99)
        While Not (EOF(1))
            Line Input #1, WW
            NumEcf = Mid(WW, 1, 2)
            Produto = Mid(WW, 4, 7)
            If Produto = "99999-9" Then
                Cancelado(Val(NumEcf)) = Mid(WW, 22, 11)
            End If
        Wend
        Close #1
        '************************************************************************************************************************
        Open Arq For Input As #1
        '************************************************************************************************************************
        Ac = 0
        While Not (EOF(1))
            Line Input #1, WW
            Produto = Mid(WW, 4, 7)
            If Produto <> "99999-9" Then
                If Ac = 0 Then
                    NumEcf = Mid(WW, 1, 2)
                    GoSub GeraHead
                    Ac = 1
                End If
                If NumEcf <> Mid(WW, 1, 2) Then
                    NumEcf = Mid(WW, 1, 2)
                    GoSub GeraHead
                End If
                Quantidade = Mid(WW, 12, 9)
                If Quantidade = 0 Then Quantidade = 1
                Custo = Mid(WW, 22, 11)
                Unitario = MVal(Custo) / MVal(Quantidade)
                '****************************************************************************************************************
                GoSub GeraProduto
                '****************************************************************************************************************
            End If
        Wend
        Close #1
        Arquivo.CommitTrans
        '************************************************************************************************************************
        Me.Hide
        MsgBox MsLista, , "GERADO VENDAS Ecf ..."
        '************************************************************************************************************************
    Else
        MsgBox "Não existe o Arquivo" + Chr(13) + Chr(13) + Arq, vbCritical, "Atenção  ! ! !"
    End If
    Arq = "C:\Linner\ImpEcf.Txt"
    If ArquivExiste(Arq) Then Kill Arq
    FrmMnuWorkEmp.Show
    Unload Me
    Exit Sub
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD PEDIDO ******************************************************************
    '****************************************************************************************************************************
    Data = DatBase
    Empresa = TblWorkEmp("Empresa")
    GemsOk = ""
    CANCELADOOK = ""
    Ecf = NumEcf
    '****************************************************************************************************************************
    Icms = 0
    IcmsSt = 0
    BaseIcms = 0
    BaseIcmsSt = 0
    ValorContabil = 0
    ValorTotal = 0
    '****************************************************************************************************************************
    TipoMovimento = "001"
    '****************************************************************************************************************************
    Cfop = "5102"
    '****************************************************************************************************************************
    UsuarioCadastro = Usuariooracle
    Observacao = "GERADO BASE RESUMO Ecf DO DIA"
    '****************************************************************************************************************************
    Arq = "F:\Livros\" + TblWorkEmp("Empresa") + DatBase + ".LXT"
    Inicial = "000000"
    Final = "000000"
    If ArquivExiste(Arq) Then
        Open Arq For Input As #100
        Inicial = "999999"
        Final = "000000"
        While Not (EOF(100))
            Line Input #100, Wz
            If Mid(Wz, 4, 2) = Ecf Then
                If Mid(Wz, 23, 6) < Inicial Then Inicial = Mid(Wz, 23, 6)
                If Mid(Wz, 30, 6) > Final Then Final = Mid(Wz, 30, 6)
            End If
        Wend
        Close 100
        Final = Right("000000" + Mid(Str(Val(Final) + 1), 2, 6), 6)
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaEcf("Registro")) Then
        Registro = Empresa + "000001"
    Else
        Registro = CStr(Val(TblVendaEcf("Registro")) + 1)
    End If
    MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = Ecf: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Inicial": CpoTxt(NCpo) = Inicial: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Final": CpoTxt(NCpo) = Final: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cancelado": CpoTxt(NCpo) = Cancelado(Val(Ecf)): CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "GemsOK": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CANCELADOOK: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsST": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsST": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
    '****************************************************************************************************************************
    '********************************************* MULTIUSUARIO *****************************************************************
    '****************************************************************************************************************************
    Mult = False
10
    SQL = "SELECT * FROM VendaEcf WHERE Registro = " + MSqlStr(Registro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Mult = True
        Registro = CStr(Val(Registro) + 1)
        MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
        GoTo 10
    End If
    Set TblCons = Nothing
    SQL = "INSERT INTO VendaEcf(" + Chr(13)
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
    '****************************************************************************************************************************
    MsListaLinha = MsListaLinha + "Ecf:" + NumEcf + " DIA:" + Left(CStr(Data), 2) + "  " + Registro
    'If Len(MsListaLinha) > 60 Then
    If Len(MsListaLinha) > 6 Then
        MsLista = MsLista + MsListaLinha + Chr(13)
        MsListaLinha = ""
    Else
        MsListaLinha = MsListaLinha + "  "
    End If
    '****************************************************************************************************************************
    Return
GeraProduto:
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If Quantidade = 0 Then Return
    SQL = "SELECT Nome,Unidade, Situacao, CustoFinal , Ipi, Icm, Departamento,Decreto FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        Return
    End If
    Nome = TblCons("Nome")
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Unidade = "UN" '        TblCons("Unidade")
    STributaria = TblCons("Situacao")
    Departamento = TblCons("Departamento")
    Decreto = TblCons("Decreto")
    Situacao = TblCons("Situacao")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
    Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
    TipoSTrib = TblConsLivSTributaria("Tipo")
    If TipoSTrib <> "ST" Then
        Chave = Decreto + "-" + UF + "-" + Cfop
    Else
        If Right(Cfop, 3) = "152" Then
            Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "409"
        Else
            Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "411"
        End If
    End If
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
    Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
    If TblConsDecreto.EOF Then
        DoEvents
        Ms = Produto + " " + Nome + Chr(13) + Chr(13)
        Ms = Ms + "Não existe a CHAVE " + Chave + Chr(13) + Chr(13)
        Ms = Ms + " no Departamentos Fiscais/Decretos"
        MsgBox UCase(Ms), vbCritical, "Atenção ! ! !"
        DoEvents
        Icms = 0
        BasedeCalculoIcms = 0
        BasedeCalculoIpi = 0
        Reducao = 0
    Else
        Icms = TblConsDecreto("IcmsAliquota")
        If AliquotaPadrao <> 0 And Icms <> 0 Then Icms = AliquotaPadrao                          ' EMPRESA SAÍDA - EPP MICROEMPRESA
        BasedeCalculoIcms = TblConsDecreto("IcmsBase")
        Reducao = 100 - BasedeCalculoIcms
    End If
    '****************************************************************************************************************************
    'NAO CALCULA REDUÇÃO
    '****************************************************************************************************************************
    If Reducao <> 0 Then
        BasedeCalculoIcms = 100
        Icms = Int(Icms * (1 - Reducao / 100))
        Reducao = 0
    End If
    '****************************************************************************************************************************
    Set TblConsDecreto = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfItem(" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " Nome," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " Quantidade," + Chr(13)
    SQL = SQL + " Unitario," + Chr(13)
    SQL = SQL + " Total," + Chr(13)
    SQL = SQL + " Icms," + Chr(13)
    SQL = SQL + " Desconto," + Chr(13)
    SQL = SQL + " BaseIcms," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " Custo," + Chr(13)
    SQL = SQL + " BaseIcmsSt," + Chr(13)
    SQL = SQL + " ValorIcmsSt)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(Produto) + "," + Chr(13)                        'Produto
    SQL = SQL + MSqlStr(Nome) + "," + Chr(13)                           'Nome
    SQL = SQL + MSqlStr(Unidade) + "," + Chr(13)                        'Unidade
    MascTip = "99999999#.###": MascCpo = Quantidade: Mascara            'Quantidade
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Unitario: Mascara             'Unitario
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Custo: Mascara                'Total
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Icms: Mascara                 'Icms
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara                  'Desconto
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Unitario * BasedeCalculoIcms / 100: Mascara  'BaseIcms
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Reducao: Mascara              'Reducao
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.###": MascCpo = "0": Mascara                   'Custo
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                              ' BaseIcmsSt
    SQL = SQL + MSqlNum(0) + ")"                                        ' ValorIcmsSt
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PRODUTOS *********************************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfProd(" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " Quantidade," + Chr(13)
    SQL = SQL + " Unitario," + Chr(13)
    SQL = SQL + " Total)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(Produto) + "," + Chr(13)               'Produto
    MascTip = "99999999#.###": MascCpo = Quantidade: Mascara            'Quantidade
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Unitario: Mascara             'Unitario
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Custo: Mascara                'Total
    SQL = SQL + MSqlStr(MascRet) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub CmdEmissao_Click(Index As Integer)
    Dim ArquivoBase As String
    Screen.MousePointer = vbHourglass
    For A = 0 To 999
        Arq = "F:\FATECF\PDV" + MFormat(A, "###") + ".TMP"
        If Not (ArquivExiste(Arq)) Then
            ArquivoBase = "F:\FATECF\PDV" + MFormat(A, "###") + ".TMP"
            Sequencial = A
            GoTo 100
        End If
    Next A
    MsgBox "Excedeu 999 arquivos ...", vbCritical, "Atenção ! ! !"
    TabNavegacao.Tab = 0
    Exit Sub
100
    Screen.MousePointer = 0
    Me.Hide
    If Index = 0 Then
        Msg = MsgBox("Confirme a emissão da Leitura [X] ", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            Arq = ArquivoBase
            Open Arq For Output Lock Read Write As #1
            Print #1, "6";
            If Left(ServicoOracle, 5) <> "BALAU" Then
                Print #1, String$(22, "0")
            Else
                Print #1,
            End If
            Close
            ArqDes = Replace(Arq, "TMP", "TXT")
            ArqDes = Replace(ArqDes, "F:\FATECF\PDV", "F:\FATECF\TX\PDV")
            FileCopy Arq, ArqDes
            Kill Arq
            GoTo 2000
        End If
    End If
    If Index = 1 Then
        If TlbOpcoes.Buttons(1).Enabled = False Then
            If TxtRegistro <> "" Then
                MsgBox "Calcule e Grave o Registro em Processo", vbCritical, "Atenção ! ! !"
                TabNavegacao.Tab = 0
                GoTo 2000
            End If
        End If
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtIni = MascRetSql
        MascTip = "##/##/####": MascCpo = Format(TblWorkEmp("Data"), "DD/MM/YYYY"): Mascara: DtFin = MascRetSql
        '************************************************************************************************************************
        SQL = "SELECT * FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND Inicial IS NULL"
        SQL = SQL + " AND Final IS NULL"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Set TblCons = Nothing
            GoTo 2000
        End If
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Arq = "F:\FATECF\PDV" + MFormat(Sequencial, "###") + ".TMP"
            Open Arq For Output As #1
            Print #1, "1";                                                                                       '001/001 FIXO
            MascTip = "###########": MascCpo = TblCons("Desconto") * 100: Mascara
            Print #1, MascRet;                                                                                   '002/012 VALOR Desconto TOTAL
            Print #1, String(11, "0");                                                                           '013/003 VALOR ACRESCIMO TOTAL
            Print #1,
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " VendaEcfItem.Produto AS Produto ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Nome AS Nome ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Unidade AS Unidade ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Quantidade AS Quantidade ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Unitario AS Unitario ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Total AS Total ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Icms AS Icms ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Desconto AS Desconto ," + Chr(13)
            SQL = SQL + " VendaEcfItem.BaseIcms AS BaseIcms ," + Chr(13)
            SQL = SQL + " LivSTributaria.Tipo AS Tipo ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Reducao AS Reducao ," + Chr(13)
            SQL = SQL + " VendaEcfItem.Custo AS Custo " + Chr(13)
            SQL = SQL + " FROM  VendaEcfItem,LivSTributaria " + Chr(13)
            SQL = SQL + " WHERE VendaEcfItem.Situacao = LivSTributaria.Codigo" + Chr(13)
            SQL = SQL + " AND   VendaEcfItem.Registro = " + AspTip + TblCons("Registro") + AspTip + Chr(13)
            SQL = SQL + " ORDER BY VendaEcfItem.Produto "
            Set TblConsItem = AbreTabela.SqlSELECT(SQL)
            TblConsItem.MoveFirst
            While Not (TblConsItem.EOF)
                Print #1, "2";                                                                                  'TIPO
                Print #1, String$(7, "0") + Left(TblConsItem("Produto"), 5) + Right(TblConsItem("Produto"), 1); 'CODIGO
                Quantidade = CStr(TblConsItem("Quantidade"))
                Descricao = Left(Trim(Quantidade + " " + TblConsItem("Unidade") + " " + TblConsItem("Nome")), 25)
                Print #1, Left(Descricao + Space(60), 60);                                                      'NOME
                Print #1, "0001000";                                                                            'QUANTIDADE
                Totalizador = "T"                                                                               'TOTALIZADOR
                If TblConsItem("Icms") = 18 Then Totalizador = "T"
                If TblConsItem("Icms") = 25 Then Totalizador = "T"
                If TblConsItem("Icms") = 12 Then Totalizador = "T"
                If TblConsItem("Icms") = 7 Then Totalizador = "T"
                If TblConsItem("Icms") = 0 And TblConsItem("Tipo") = "IS" Then Totalizador = "I"
                If TblConsItem("Icms") = 0 And TblConsItem("Tipo") = "ST" Then Totalizador = "S"
                Print #1, Totalizador;                                                                          'TOTALIZADOR
                MascTip = "####": MascCpo = TblConsItem("Icms") * 100: Mascara
                Print #1, MascRet;                                                                              'ALIQUOTA
                MascTip = "###########": MascCpo = Int(TblConsItem("Total") * 100): Mascara
                Print #1, MascRet                                                                                'TOTAL
                TblConsItem.MoveNext
            Wend
            Set TblConsItem = Nothing
            'LOJA 01             LOJA 03
            '01 - Dinheiro       01 - Dinheiro
            '02 - Cheque         02 - Cheque
            '03 - Cartao         03 - Ticket
            '04 - Ticket         04 - Cartao
            '05 - Vale           05 - Vale
            '06 - Contra Vale    06 - Contra Vale
            '07 - Outros         07 - Outros
            Print #1, "3";
            Print #1, "01";                                                                                          'DINHEIRO
            MascTip = "###########": MascCpo = TblCons("ValorTotal") * 100: Mascara
            Print #1, MascRet                                                                                        'TOTAL
           'Print #1, "4";                                                                                           '001/001 FIXO
           'Print #1, "Km:" + TxtKm                                                                                  'MENSAGEM
           'Print #1,
            '********************************************************************************************************************
            Close
            ArqDes = Replace(Arq, "TMP", "TXT")
            ArqDes = Replace(ArqDes, "F:\FATECF\PDV", "F:\FATECF\TX\PDV")
            FileCopy Arq, ArqDes
            Kill Arq
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcf SET "
            SQL = SQL + " Ecf = " + MSqlStr("01") + "," + Chr(13)
            SQL = SQL + " Inicial = " + AspTip + "SEQ" + MFormat(Sequencial, "###") + AspTip + "," + Chr(13)
            SQL = SQL + " Final = " + AspTip + "SEQ" + MFormat(Sequencial, "###") + AspTip + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " Registro = " + AspTip + TblCons("Registro") + AspTip + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Sequencial = Sequencial + 1
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        GoTo 2000
    End If
    If Index = 2 Then
        Msg = MsgBox("Confirme a emissão da Leitura [Z] ", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            Msg = MsgBox("    APÓS A EMISSÃO DA LEITURA [Z] " + Chr(13) + "Será IMPOSSÍVEL emitir mais cupons HOJE" + Chr(13) + Chr(13) + "Confirme a emissão da Leitura [Z] ", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
            Screen.MousePointer = vbHourglass
            If Msg = vbYes Then
                Arq = ArquivoBase
                Open Arq For Output Lock Read Write As #1
                Print #1, "7";
                If Left(ServicoOracle, 5) <> "BALAU" Then
                    Print #1, String$(22, "0")
                Else
                    Print #1,
                End If
                Close
                '****************************************************************************************************************
                ArqDes = Replace(Arq, "TMP", "TXT")
                ArqDes = Replace(ArqDes, "F:\FATECF\PDV", "F:\FATECF\TX\PDV")
                FileCopy Arq, ArqDes
                Kill Arq
                '****************************************************************************************************************
                Open ArqBat For Output As #1
                Print #1, "@Echo Off"
                Print #1, "Cls"
                Print #1, "F:"
                Print #1, "CD \FATECF\TX"
                Print #1, "F:\UTIL\NUKE F:\FATECF\TX"
                Print #1, "F:"
                Print #1, "CD \FATECF\RX"
                Print #1, "F:\UTIL\NUKE F:\FATECF\RX"
                Print #1, "EXIT"
                Close
                '****************************************************************************************************************
                RetVal = Shell(ArqBat, vbNormalFocus)
                '****************************************************************************************************************
                GoTo 2000
            End If
        End If
    End If
    If Index = 3 Then
        Msg = MsgBox("Confirme o Cancelamento do Ultimo Cupom ", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = "SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            SQL = SQL + " AND Inicial IN (SELECT MAX(Inicial) FROM VendaEcf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")"
            Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
            Ler_Tabela
            '********************************************************************************************************************
            Arq = ArquivoBase
            Open Arq For Output Lock Read Write As #1
            Print #1, "5";
            If Left(ServicoOracle, 5) <> "BALAU" Then
                Print #1, String$(22, "0")
            Else
                Print #1,
            End If
            Close
            ArqDes = Replace(Arq, "TMP", "TXT")
            ArqDes = Replace(ArqDes, "F:\FATECF\PDV", "F:\FATECF\TX\PDV")
            FileCopy Arq, ArqDes
            Kill Arq
            TxtCancelado = TxtValorContabil
            TxtFinal = MFormat(TxtFinal + 1, "######")
            TxtCanceladoOk = "X"
            Gravar_Tabela
            '********************************************************************************************************************
            SQL = "DELETE VendaEcfItem WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "DELETE VendaEcfProd WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "DELETE VendaEcfFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            GoTo 2000
        End If
    End If
    If Index = 4 Then
        Screen.MousePointer = vbHourglass
        Arq = ArquivoBase
        Open Arq For Output Lock Read Write As #1
        Print #1, "9";
        If Left(ServicoOracle, 5) <> "BALAU" Then
            Print #1, String$(22, "0")
        Else
            Print #1,
        End If
        Close
        ArqDes = Replace(Arq, "TMP", "TXT")
        ArqDes = Replace(ArqDes, "F:\FATECF\PDV", "F:\FATECF\TX\PDV")
        FileCopy Arq, ArqDes
        Kill Arq
        GoTo 2000
    End If
2000
    Close
    If Index = 1 Then
        SQL = "SELECT Count(*) FROM VendaEcf WHERE  Data  BETWEEN " + DtIni + " AND " + DtFin
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND Inicial IS NULL"
        SQL = SQL + " AND Final IS NULL"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not IsNull(TblCons(0)) Then
            If TblCons(0) > 0 Then
                CmdEmissao(1).Enabled = True
                CmdEmissao(1).Caption = "A Emitir : " + CStr(TblCons(0))
                CmdEmissao(1).SetFocus
                Exit Sub
            End If
        End If
        Set TblCons = Nothing
    End If
    Me.Show
    DoEvents
    Screen.MousePointer = 0
    Limpa_Campos
    Ativa_Botao
    Exit Sub
End Sub
Private Sub CmdSair_Click()
    Screen.MousePointer = vbHourglass
    FraEcf.Visible = False
    For A = 0 To 4
        LblNavegacao(A).Visible = True
    Next A
    Close
    '****************************************************************************************************************************
    SQL = "SELECT Registro ,Final FROM VendaEcf WHERE SUBSTR(Final,1,3)=" + AspTip + "PDV" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Arq = "F:\FATECF\RX\" + TblCons("Final") + ".Txt"
            If ArquivExiste(Arq) Then
                Open Arq For Input As #1
                If Not (EOF(1)) Then
                    Line Input #1, WW
                    '************************************************************************************************************
                    SQL = "UPDATE VendaEcf SET " + Chr(13)
                    SQL = SQL + " Ecf = " + MSqlStr("01") + "," + Chr(13)
                    SQL = SQL + " Inicial = " + AspTip + MFormat(WW, "######") + AspTip + "," + Chr(13)
                    SQL = SQL + " Final = " + AspTip + MFormat(WW, "######") + AspTip + " " + Chr(13)
                    SQL = SQL + " WHERE" + Chr(13)
                    SQL = SQL + " Registro = " + AspTip + TblCons("Registro") + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    Close #1
                End If
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    TabNavegacao.Visible = True
    Limpa_Campos
    Ativa_Botao
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** PROD *************************************************************************
'*********************************************************************************************************************************
Private Sub CmdProd_GotFocus(Index As Integer)
    ScrollProd.Value = 60
    FraProdNavega.Left = 60
End Sub
Private Sub CmdProd_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdProd_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdProd(Index).SetFocus
End Sub
Private Sub CmdProd_Click(Index As Integer)
    If TxtGridProd(0) = "" Then
        TxtGridProd(0).SetFocus
        Exit Sub
    End If
    If Index = 2 Then
        If TxtGridProd(0) = "" Then
            MsgBox "Selecione um Produto Cabeça", vbExclamation, "Atenção ! ! !"
            TxtGridProd(0).SetFocus
            Exit Sub
        End If
        If MVal(TxtGridProd(3)) = 0 Then
            MsgBox "Informe a Quantidade do Produto Cabeça ", vbExclamation, "Atenção ! ! !"
            TxtGridProd(3).SetFocus
            Exit Sub
        End If
        AjustarSubItem = True
        Transfer = "ECF: " + TxtRegistro + "@" + TxtGridProd(0) + " " + TxtGridProd(1) + "  QTD:" + TxtGridProd(3) + " " + TxtGridProd(2) + "   VLR:" + TxtGridProd(5)
        Me.Hide
        Set Foco = TxtGridProd(5)
        FrmDisplayFormula.Show
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaEcfProdTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Produto = " + AspTip + TxtGridProd(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaEcfProdTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Quantidade" + ", " + Chr(13)
        SQL = SQL + "Unitario" + ", " + Chr(13)
        SQL = SQL + "Total" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridProd(0) + AspTip + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridProd(3)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridProd(4)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridProd(5)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayProd
    '****************************************************************************************************************************
    For A = 0 To 5
        TxtGridProd(A) = ""
    Next A
    TxtGridProd(0).SetFocus
End Sub
Private Sub DisplayProd()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " VendaEcfProdTmp.Produto AS " + DBGridProd.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome AS " + DBGridProd.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Unidade AS " + DBGridProd.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " VendaEcfProdTmp.Quantidade AS " + DBGridProd.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " VendaEcfProdTmp.Unitario AS " + DBGridProd.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " VendaEcfProdTmp.Total AS " + DBGridProd.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " VendaEcfProdTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcfProdTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY VendaEcfProdTmp.Produto"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaEcfProd.Close
    On Error GoTo 0
    TblGridVendaEcfProd.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProd.DataSource = TblGridVendaEcfProd
    If Not (TblGridVendaEcfProd.EOF) Then TblGridVendaEcfProd.MoveLast
End Sub
Private Sub DisplayDist()
    If Fisco = False Then Exit Sub
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " VendaEcfDist.Produto AS Produto , " + Chr(13)
    SQL = SQL + " CadProduto.Nome AS Nome  , " + Chr(13)
    SQL = SQL + " CadProduto.Unidade AS Unidade , " + Chr(13)
    SQL = SQL + " VendaEcfDist.Quantidade AS Quantidade , " + Chr(13)
    SQL = SQL + " VendaEcfDist.Unitario AS Unitario, " + Chr(13)
    SQL = SQL + " VendaEcfDist.Total AS Total" + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " VendaEcfDist ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcfDist.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcfDist.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcfDist.Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " ORDER BY VendaEcfDist.Produto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaDistribuicao.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Produto") + " "
            Ms = Ms + Left(TblCons("Nome") + Space(51), 51)
            Ms = Ms + Left(TblCons("Unidade") + Space(3), 3)
            Ms = Ms + MFormat(TblCons("Quantidade"), "9999999#,#")
            Ms = Ms + MFormat(TblCons("Unitario"), "99999#,####")
            Ms = Ms + MFormat(TblCons("Total"), "9999999#,###")
            ListaDistribuicao.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdProdFirst_Click()
    If Not (TblGridVendaEcfProd.EOF) Then TblGridVendaEcfProd.MoveFirst
    CmdProdFirst.SetFocus
End Sub
Private Sub CmdProdPrevious_Click()
    On Error Resume Next
    If Not TblGridVendaEcfProd.BOF Then TblGridVendaEcfProd.MovePrevious
    If DBGridProd.Row < 0 Then TblGridVendaEcfProd.MoveFirst
    CmdProdPrevious.SetFocus
End Sub
Private Sub CmdProdNext_Click()
    If Not TblGridVendaEcfProd.EOF Then TblGridVendaEcfProd.MoveNext
    If DBGridProd.Row < 0 Then TblGridVendaEcfProd.MoveLast
    CmdProdNext.SetFocus
End Sub
Private Sub CmdProdLast_Click()
    If Not (TblGridVendaEcfProd.EOF) Then TblGridVendaEcfProd.MoveLast
    CmdProdLast.SetFocus
End Sub
Private Sub DBGridProd_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 5
        TxtGridProd(A) = DBGridProd.Columns(A)
    Next A
    TxtGridProd(0).SetFocus
End Sub
Private Sub TxtGridProd_GotFocus(Index As Integer)
    If Index = 0 Then MensStatusBar "[F1]-Grid"
    TxtGridProd(Index).SelStart = 0
    TxtGridProd(Index).SelLength = Len(TxtGridProd(Index))
    TxtGridProd(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridProd(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 120 Then Scroll = 120
    ScrollProd.Value = Scroll
    FraProdNavega.Left = -ScrollProd.Value + 60
    If Index = 4 Then
        UnitarioOld = MVal(TxtGridProd(Index))
    End If
End Sub
Private Sub TxtGridProd_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridProd(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridProd(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridProd_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index >= 5 Then
            CmdProd(0).SetFocus
            Exit Sub
        Else
            If Index = 0 And TxtGridProd(0) <> "" Then
                MascTip = "#####-#": MascCpo = TxtGridProd(0): Mascara: TxtGridProd(0) = MascRet
                SQL = "SELECT Codigo FROM CadProduto WHERE Codigo= " + AspTip + TxtGridProd(0) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If (TblCons.EOF) Then
                    MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção ! ! !"
                    Set TblCons = Nothing
                    For A = 0 To 10: TxtGridProd(A) = "": Next A
                        TxtGridProd(0).SetFocus
                        Exit Sub
                    End If
                End If
                If Index = 0 And TxtGridProd(0) = "" Then
                    TabNavegacao.Tab = 1
                    CmdOkEfetivar(1).SetFocus
                    Exit Sub
                Else
                    If Index = 0 Then
                        TxtGridProd(3).SetFocus
                    Else
                        SendKeys "{TAB}"
                    End If
                    Exit Sub
                End If
            End If
        End If
        If Index = 0 Then
            If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
        End If
End Sub
Private Sub TxtGridProd_LostFocus(Index As Integer)
    TxtGridProd(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridProd(0) = "" Then Exit Sub
    '****************************************************************************************************************************
    If TxtEmpresa = "" Then MsgBox "Informe Empresa", vbExclamation, "Atenção ! ! !": GoSub Limpar: TabNavegacao.Tab = 0: TxtEmpresa.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then MsgBox "Informe Tipo de Movimento", vbExclamation, "Atenção ! ! !": GoSub Limpar: TabNavegacao.Tab = 0: TxtTipoMovimento.SetFocus: Exit Sub
    If TxtCfop = "" Then MsgBox "Informe CFOP", vbExclamation, "Atenção ! ! !": GoSub Limpar: TabNavegacao.Tab = 0: TxtCfop.SetFocus: Exit Sub
    MascTip = "#####-#": MascCpo = TxtGridProd(0): Mascara: TxtGridProd(0) = MascRet
    If MascRet = "00000-0" Then Exit Sub
    If Index = 0 And Opcao = "A" Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " VendaEcfProdTmp.Produto AS " + DBGridProd.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " CadProduto.Nome AS " + DBGridProd.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " CadProduto.Unidade AS " + DBGridProd.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfProdTmp.Quantidade AS " + DBGridProd.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfProdTmp.Unitario AS " + DBGridProd.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " VendaEcfProdTmp.Total AS " + DBGridProd.Columns(5).DataField + "  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " VendaEcfProdTmp, " + Chr(13)
        SQL = SQL + " CadProduto " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " VendaEcfProdTmp.Produto = Cadproduto.Codigo "
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " VendaEcfProdTmp.Produto = " + AspTip + TxtGridProd(0) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            For A = 0 To 5
                If Not (IsNull(TblCons(A))) Then
                    TxtGridProd(A) = TblCons(A)
                Else
                    TxtGridProd(A) = ""
                End If
            Next A
        End If
        Set TblCons = Nothing
    End If
    If Index = 0 Then
        If Len(TxtGridProd(0)) <> 0 Then
            If Len(TxtGridProd(0)) = 8 Then
                SQL = "SELECT Codigo FROM CadProduto WHERE Classificacao = " + AspTip + TxtGridProd(0) + AspTip + " OR ClassificacaoOld = " + AspTip + TxtGridProd(0) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                TxtGridProd(0) = TblCons("Codigo")
                Set TblCons = Nothing
            End If
            If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                SQL = "SELECT Codigo, Nome,Situacao, ConversorUnidade AS Unidade,Tabela FROM CadProduto WHERE Codigo= " + AspTip + TxtGridProd(0) + AspTip
            Else
                SQL = "SELECT Codigo, Nome,Situacao, Unidade AS Unidade,Tabela FROM CadProduto WHERE Codigo= " + AspTip + TxtGridProd(0) + AspTip
            End If
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TxtGridProd(0) <> TblCons("Codigo") Or TxtGridProd(0) = "" Then TxtGridProd(0) = TblCons("Codigo")
            If TxtGridProd(1) = "" Then TxtGridProd(1) = TblCons("Nome")
            If TxtGridProd(2) = "" Then TxtGridProd(2) = TblCons("Unidade")
            If TxtGridProd(4) = "" Then TxtGridProd(4) = TblCons("Tabela")
        End If
    End If
    If Index = 3 Or Index = 4 Then
        VrTotal = MVal(TxtGridProd(3)) * MVal(TxtGridProd(4))
        MascTip = "9999999#.##": MascCpo = VrTotal: Mascara
        TxtGridProd(5) = MascRet
    End If
    If Index = 5 Then
        If MVal(TxtGridProd(3)) <> 0 Then
            VrUnitario = Int(MVal(TxtGridProd(5)) / MVal(TxtGridProd(3)) * 10000 + 0.99) / 10000
            MascTip = "9999999#.####": MascCpo = VrUnitario: Mascara
            TxtGridProd(4) = MascRet
        End If
    End If
    For A = 0 To 5
        MascTip = ""
        If A = 0 Then MascTip = "#####-#"              'Produto
        If A = 3 Then MascTip = "999999#,###"          'Quantidade
        If A = 4 Then MascTip = "999999#,##"           'Unitario
        If A = 5 Then MascTip = "99999999#,##"         'Total
        If MascTip <> "" Then
            MascCpo = TxtGridProd(A): Mascara: TxtGridProd(A) = MascRet
        End If
    Next A
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
Limpar:
    For A = 0 To 5
        TxtGridProd(A) = ""
    Next A
    Return
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    AjustarNumeracao
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Transfer = ""
    Limpa_Campos
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    ToolTip.Destroy
End Sub
Private Sub AjustarNumeracao()
    SQL = "SELECT ROWID,Inicial FROM VendaEcf"
    SQL = SQL + " WHERE Data = " + MSqlDat(TblWorkEmp("Data"))
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND SUBSTR(Inicial,1,3) = " + MSqlStr("SEQ")
    Set TblEcfCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblEcfCons.EOF) Then
        TblEcfCons.MoveFirst
        While Not (TblEcfCons.EOF)
            '********************************************************************************************************************
            Numeracao = "000000"
            Arq = "F:\FATECF\RX\PDV" + Mid(TblEcfCons("Inicial"), 4) + ".TXT"
            If ArquivExiste(Arq) Then
                ArqDes = "C:\Linner\PDV" + Mid(TblEcfCons("Inicial"), 4) + ".TXT"
                FileCopy Arq, ArqDes
                Open ArqDes For Input As #1
                Line Input #1, WW
                Numeracao = WW
                Close #1
                Kill Arq
            End If
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcf SET "
            SQL = SQL + " Ecf = " + MSqlStr("01") + "," + Chr(13)
            SQL = SQL + " Inicial = " + AspTip + MFormat(Numeracao, "######") + AspTip + "," + Chr(13)
            SQL = SQL + " Final = " + AspTip + MFormat(Numeracao, "######") + AspTip + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " ROWID = " + AspTip + TblEcfCons("ROWID") + AspTip + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblEcfCons.MoveNext
        Wend
    End If
    Set TblEcfCons = Nothing
End Sub
Private Sub ImportarDbf()
    Dim Ecf As String
    Dim TotQtd(99, 25) As Double
    Dim TotValor(99, 25) As Double
    Dim Dept As Integer
    Dim Depto As Integer
    Dim NumEcf As Integer
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = Format(CDate(TblWorkEmp("Data")), "DDMMYY"): Mascara
    SQL = "SELECT Count(*) FROM VendaEcf"
    SQL = SQL + " WHERE Data = " + MascRetSql
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        MsgBox "Existem " + CStr(TblCons(0)) + " Lançamentos nesta data" + Chr(13) + Chr(13) + "Impossivel carregar novamente ...", vbExclamation, "Atenção  ! ! !"
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDbf(99) As Variant
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    DatBase = Format(CDate(TblWorkEmp("Data")), "DDMMYY")
    '****************************************************************************************************************************
    Msg = MsgBox("Confirme a importação da Movimentação das Vendas das EcfS" + Chr(13) + Chr(13) + "         Empresa : " + TblWorkEmp("Empresa") + "      -       " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + "  ????", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then Unload Me: Exit Sub
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    ArqDbf = TblWorkEmp("Empresa") + DatBase + ".DBF"   ' PRODUTOS
    ArqDff = DatBase + TblWorkEmp("Empresa") + ".Dff"   ' LIVROS
    ArqLxt = TblWorkEmp("Empresa") + DatBase + ".LXT"   ' LIVROS/LEITURA Z
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Varejo\Dbf\" + ArqDbf)) Then
        MsgBox UCase("Não existe o Arquivo" + Chr(13) + Chr(13) + "F:\Varejo\Dbf\" + ArqDbf), vbCritical, "Atenção  ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Varejo\Dbf\" + ArqDff)) Then
        MsgBox UCase("Não existe o Arquivo" + Chr(13) + Chr(13) + "F:\Varejo\Dbf\" + ArqDff), vbCritical, "Atenção  ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (ArquivExiste("F:\Varejo\Dbf\" + ArqLxt)) Then
        MsgBox UCase("Não existe o Arquivo" + Chr(13) + Chr(13) + "F:\Varejo\Dbf\" + ArqLxt), vbCritical, "Atenção  ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    Dim ArquivoDBF As ADODB.Connection
    Conn = "DSN=DBF;"
    Set ArquivoDBF = New Connection
    With ArquivoDBF
        .ConnectionString = Conn
        .CursorLocation = adUseClient
        .Open
    End With
    Set ComandoDBF = New Command
    Dim TblDbf As Recordset
    Set TblDbf = New Recordset
    '****************************************************************************************************************************
    SQL = "SELECT Usuario FROM MnuUsuario ORDER BY Usuario"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    UsuCod = 0
    While Not (TblCons.EOF)
        UsuCod = UsuCod + 1
        If TblCons("Usuario") = Usuariooracle Then GoTo 500
        TblCons.MoveNext
    Wend
500
    MascTip = "###": MascCpo = UsuCod: Mascara
    Arq = UCase("F:\Varejo\Dbf\" + Left(Usuariooracle, 2) + MascRet + "Dbf")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If ArquivExiste(Arq + ".Dbf") Then Kill Arq + ".Dbf"
    FileCopy UCase("F:\Varejo\Dbf\" + ArqDbf), Arq + ".Dbf"
    '****************************************************************************************************************************
    '0 - Redutor
    '1 - Ean
    '2 - Quantidade
    '3 - Data
    '4 - Horas
    '5 - Ecf
    '6 - Total
    '****************************************************************************************************************************
    TblDbf.Open "SELECT * FROM " + Arq, ArquivoDBF, adOpenStatic, adLockOptimistic
    If Not (TblDbf.EOF) Then
        Ecf = ""
        TblDbf.MoveFirst
        While Not (TblDbf.EOF)
            If Ecf <> TblDbf(5) Then
                Ecf = TblDbf(5)
                GoSub GeraHead
            End If
            '********************************************************************************************************************
            Produto = Left(TblDbf(0), 5) + "-" + Right(TblDbf(0), 1)
            Quantidade = TblDbf(2)
            If Quantidade = 0 Then Quantidade = 1
            Custo = TblDbf(6)
            Unitario = MVal(Custo) / MVal(Quantidade)
            '********************************************************************************************************************
            GoSub GeraProduto
            '********************************************************************************************************************
            Me.Caption = "Importando Registro : " + Registro + "     Empresa : " + Empresa + "     Ecf  : " + Ecf + "     Produto  : " + Produto
            '********************************************************************************************************************
            TblDbf.MoveNext
        Wend
    End If
    TblDbf.Close
    '****************************************************************************************************************************
    SQL = "SELECT Usuario FROM MnuUsuario ORDER BY Usuario"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    UsuCod = 0
    While Not (TblCons.EOF)
        UsuCod = UsuCod + 1
        If TblCons("Usuario") = Usuariooracle Then GoTo 1000
        TblCons.MoveNext
    Wend
1000
    MascTip = "###": MascCpo = UsuCod: Mascara
    Arq = UCase("F:\Varejo\Dbf\" + Left(Usuariooracle, 2) + MascRet + "Dff")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    FileCopy "F:\Varejo\Dbf\" + ArqDff, Arq + ".Dbf"
    '****************************************************************************************************************************
    '0 - Data
    '1 - Ecf
    '2 - Departamento
    '3 - Quantidade
    '4 - Total
    '5 - Demais
    '****************************************************************************************************************************
    TblDbf.Open "SELECT * FROM " + Arq, ArquivoDBF, adOpenStatic, adLockOptimistic
    If Not (TblDbf.EOF) Then
        TblDbf.MoveFirst
        While Not (TblDbf.EOF)
            NumEcf = TblDbf(1)
            Quantidade = 1
            Depto = MVal(MNull(TblDbf(2)))
            Total = MVal(MNull(TblDbf(4)))
            If Quantidade = 0 Then Quantidade = 1
            '********************************************************************************************************************
            If CaminhoCliente = "SAVEG" Then
                Dept = 1
                If Depto = 99 Then Dept = 0
                If Depto = 1 Then Dept = 1
                If Depto = 2 Then Dept = 2
                If Depto = 3 Then Dept = 19
                If Depto = 4 Then Dept = 20
                If Depto = 10 Then Dept = 4
                If Depto = 12 Then Dept = 4
                If Depto = 13 Then Dept = 7
                If Depto = 17 Then Dept = 1
                If Depto = 18 Then Dept = 1
                TotQtd(NumEcf, Dept) = TotQtd(NumEcf, Dept) + Quantidade
                TotQtd(NumEcf, Dept) = 1
                TotValor(NumEcf, Dept) = TotValor(NumEcf, Dept) + Total
            End If
            TblDbf.MoveNext
        Wend
    End If
    TblDbf.Close
    '****************************************************************************************************************************
    GoSub GeraItem
    '****************************************************************************************************************************
    FrmMnuWorkEmp.Show
    Unload Me
    Exit Sub
    '****************************************************************************************************************************
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD PEDIDO ******************************************************************
    '****************************************************************************************************************************
    Data = DatBase
    Empresa = TblWorkEmp("Empresa")
    GemsOk = ""
    CANCELADOOK = ""
    '****************************************************************************************************************************
    Icms = 0
    IcmsSt = 0
    BaseIcms = 0
    BaseIcmsSt = 0
    ValorContabil = 0
    ValorTotal = 0
    '****************************************************************************************************************************
    TipoMovimento = "001"
    '****************************************************************************************************************************
    Cfop = "5102"
    '****************************************************************************************************************************
    UsuarioCadastro = Usuariooracle
    Observacao = "GERADO BASE RESUMO ECF DO DIA"
    '****************************************************************************************************************************
    Arq = "F:\Varejo\Dbf\" + ArqLxt
    Inicial = "000000"
    Final = "000000"
    If ArquivExiste(Arq) Then
        Open Arq For Input As #100
        Inicial = "999999"
        Final = "000000"
        While Not (EOF(100))
            Line Input #100, Wz
            If Mid(Wz, 4, 2) = Ecf Then
                If Mid(Wz, 23, 6) < Inicial Then Inicial = Mid(Wz, 23, 6)
                If Mid(Wz, 30, 6) > Final Then Final = Mid(Wz, 30, 6)
            End If
        Wend
        Close 100
        Final = Right("000000" + Mid(Str(Val(Final) + 1), 2, 6), 6)
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaEcf("Registro")) Then
        Registro = Empresa + "000001"
    Else
        Registro = CStr(Val(TblVendaEcf("Registro")) + 1)
    End If
    MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = Ecf: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Inicial": CpoTxt(NCpo) = Inicial: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Final": CpoTxt(NCpo) = Final: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cancelado": CpoTxt(NCpo) = "0": CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "GemsOK": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CANCELADOOK: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsST": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsST": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
    '****************************************************************************************************************************
    '********************************************* MULTIUSUARIO *****************************************************************
    '****************************************************************************************************************************
    Mult = False
10
    SQL = "SELECT * FROM VendaEcf WHERE Registro = " + MSqlStr(Registro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Mult = True
        Registro = CStr(Val(Registro) + 1)
        MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
        GoTo 10
    End If
    Set TblCons = Nothing
    SQL = "INSERT INTO VendaEcf(" + Chr(13)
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
    '****************************************************************************************************************************
    MsListaLinha = MsListaLinha + "Ecf:" + Ecf + " DIA:" + Left(CStr(Data), 2) + "  " + Registro
    'If Len(MsListaLinha) > 60 Then
    If Len(MsListaLinha) > 6 Then
        MsLista = MsLista + MsListaLinha + Chr(13)
        MsListaLinha = ""
    Else
        MsListaLinha = MsListaLinha + "  "
    End If
    '****************************************************************************************************************************
    Return
GeraProduto:
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If Quantidade = 0 Then Return
    SQL = "SELECT Codigo FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
    Set TblConsProd = AbreTabela.SqlSELECT(SQL)
    If TblConsProd.EOF Then
        MsgBox "PRODUTO " + Produto + " EXISTE NO DBF E NÃO EXISTE NO CADPRODUTO", vbCritical, "Atenção ! ! !"
        Set TblConsProd = Nothing
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    Set TblConsProd = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfProd(" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " Quantidade," + Chr(13)
    SQL = SQL + " Unitario," + Chr(13)
    SQL = SQL + " Total)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(Produto) + "," + Chr(13)                        'Produto
    MascTip = "99999999#.###": MascCpo = Quantidade: Mascara            'Quantidade
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Unitario: Mascara             'Unitario
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Custo: Mascara                'Total
    SQL = SQL + MSqlStr(MascRet) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Return
GeraItem:
    For NumEcf = 1 To 99
        For Dep = 0 To 25
            If TotValor(NumEcf, Dep) > 0 Then
                If Val(Regis) <> NumEcf Then
                    Regis = Right("00" + Mid(Str(NumEcf), 2, 2), 2)
                    '************************************************************************************************************
                    MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
                    SQL = "SELECT Registro FROM VendaEcf WHERE Data = " + MascRetSql + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Ecf = " + AspTip + Regis + AspTip
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        Set TblCons = Nothing
                        GoSub GeraHead
                    Else
                        Registro = TblCons(0)
                    End If
                    Set TblCons = Nothing
                    '************************************************************************************************************
                End If
                Depto = Right("00" + Mid(Str(Dep), 2, 2), 2)
                Produto = "99999-9"
                If CaminhoCliente = "SAVEG" Then
                    If Depto = "01" Then Produto = "03599-8"
                    If Depto = "02" Then Produto = "15827-5"
                    If Depto = "03" Then Produto = "15827-5"
                    If Depto = "04" Then Produto = "03598-0"
                    If Depto = "05" Then Produto = "15827-5"
                    If Depto = "06" Then Produto = "03599-8"
                    If Depto = "07" Then Produto = "02948-3"
                    If Depto = "08" Then Produto = "02948-3"
                    If Depto = "09" Then Produto = "03599-8"
                    If Depto = "10" Then Produto = "03598-0"
                    If Depto = "11" Then Produto = "03598-0"
                    If Depto = "12" Then Produto = "03599-8"
                    If Depto = "13" Then Produto = "03599-8"
                    If Depto = "14" Then Produto = "03598-0"
                    If Depto = "15" Then Produto = "03599-8"
                    If Depto = "16" Then Produto = "15827-5"
                    If Depto = "17" Then Produto = "03599-8"
                    If Depto = "18" Then Produto = "15827-5"
                    If Depto = "19" Then Produto = "03041-4"
                    If Depto = "20" Then Produto = "03042-2"
                    If Depto = "21" Then Produto = "03041-4"
                    If Depto = "22" Then Produto = "03599-8"
                    If Depto = "23" Then Produto = "03042-2"
                    If Depto = "24" Then Produto = "15827-5"
                End If
                If Depto = "00" Then
                    SQL = "UPDATE VendaEcf SET "
                    SQL = SQL + " Cancelado = " + MSqlNum(TotValor(NumEcf, Dep))
                    SQL = SQL + " WHERE "
                    SQL = SQL + " Registro = " + MSqlStr(Registro)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                Else
                    Quantidade = 1
                    Total = TotValor(NumEcf, Dep)
                    GoSub GerarItem:
                End If
            End If
        Next Dep
    Next NumEcf
    Return
GerarItem:
    '****************************************************************************************************************************
    SQL = "SELECT Nome,Unidade, Situacao, CustoFinal , Ipi, Icm, Departamento,Decreto FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        Return
    End If
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Unidade = "UN"
    STributaria = TblCons("Situacao")
    Departamento = TblCons("Departamento")
    Decreto = TblCons("Decreto")
    Situacao = TblCons("Situacao")
    Nome = TblCons("Nome")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
    Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
    TipoSTrib = TblConsLivSTributaria("Tipo")
    If TipoSTrib <> "ST" Then
        Chave = Decreto + "-" + UF + "-" + Cfop
    Else
        If Right(Cfop, 3) = "152" Then
            Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "409"
        Else
            Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "411"
        End If
    End If
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
    Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
    If TblConsDecreto.EOF Then
        DoEvents
        Ms = Produto + " " + Nome + Chr(13) + Chr(13)
        Ms = Ms + "Não existe a CHAVE " + Chave + Chr(13) + Chr(13)
        Ms = Ms + " no Departamentos Fiscais/Decretos"
        MsgBox UCase(Ms), vbCritical, "Atenção ! ! !"
        DoEvents
        Icms = 0
        BasedeCalculoIcms = 0
        BasedeCalculoIpi = 0
        Reducao = 0
    Else
        Icms = TblConsDecreto("IcmsAliquota")
        If AliquotaPadrao <> 0 And Icms <> 0 Then Icms = AliquotaPadrao                          ' EMPRESA SAÍDA - EPP MICROEMPRESA
        BasedeCalculoIcms = TblConsDecreto("IcmsBase")
        Reducao = 100 - BasedeCalculoIcms
    End If
    '****************************************************************************************************************************
    'NAO CALCULA REDUÇÃO
    '****************************************************************************************************************************
    Reducao = 0
    Total = Int(Total * 100 + 0.5) / 100
    '****************************************************************************************************************************
    Set TblConsDecreto = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfItem(" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " Nome," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " Quantidade," + Chr(13)
    SQL = SQL + " Unitario," + Chr(13)
    SQL = SQL + " Total," + Chr(13)
    SQL = SQL + " Icms," + Chr(13)
    SQL = SQL + " Desconto," + Chr(13)
    SQL = SQL + " BaseIcms," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " Custo," + Chr(13)
    SQL = SQL + " BaseIcmsSt," + Chr(13)
    SQL = SQL + " ValorIcmsSt)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(Produto) + "," + Chr(13)                        'Produto
    SQL = SQL + MSqlStr(Nome) + "," + Chr(13)                           'Nome
    SQL = SQL + MSqlStr(Unidade) + "," + Chr(13)                        'Unidade
    MascTip = "99999999#.###": MascCpo = Quantidade: Mascara            'Quantidade
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Total: Mascara                'Unitario
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Total: Mascara                'Total
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Icms: Mascara                 'Icms
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara                  'Desconto
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Total: Mascara                'BaseIcms
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara                  'Reducao
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.###": MascCpo = Total: Mascara                 'Custo
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                              ' BaseIcmsSt
    SQL = SQL + MSqlNum(0) + ")"                                        ' ValorIcmsSt
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Importando Registro : " + Registro + "     Empresa : " + Empresa + "     Ecf  : " + Ecf + "     Produto  : " + Produto
    '****************************************************************************************************************************
    Return
End Sub
Private Sub CmdOkMarca_Click()
    If OptMarca(1).Value = True Then
        ImportarOut
        ImportarOutArj
    Else
        FrmVarPdvEcf.Show
        Unload Me
    End If
End Sub
Private Sub ImportarOut()
    Call SqlLdrExist
    '****************************************************************************************************************************
    Dim Ecf As String
    Dim TotValor(20) As Double
    Dim ProValor(20) As String
    Dim Dept As Integer
    Dim Depto As Integer
    Dim NumEcf As Integer
    '****************************************************************************************************************************
    Dim SqlLdrBuf As Integer
    Dim SqlLdrCpo As String
    Dim SqlLdrCol As Integer
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = Format(CDate(TblWorkEmp("Data")), "DDMMYY"): Mascara
    SQL = "SELECT Count(*) FROM VendaEcf"
    SQL = SQL + " WHERE Data = " + MascRetSql
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        MsgBox "Existem " + CStr(TblCons(0)) + " Lançamentos nesta data" + Chr(13) + Chr(13) + "Impossivel carregar novamente ...", vbExclamation, "Atenção  ! ! !"
        Limpa_Campos
        Ativa_Botao
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDbf(99) As Variant
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    DatBase = Format(CDate(TblWorkEmp("Data")), "DDMMYY")
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Confirme a Importação da Movimentação das Vendas das Ecfs" + Chr(13) + Chr(13) + "         Empresa : " + TblWorkEmp("Empresa") + "      -       " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + "  ????", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then Unload Me: Exit Sub
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    ImportarOk = True
    '****************************************************************************************************************************
    Dim EcfOk(99, 2)
    OKK = True
    Ms = ""
    For A = 1 To 99
        Arq = "OUT" + MFormat(A, "##") + ".TXT"
        TamVar = 0
        TamVen = 0
        If ArquivExiste("F:\VAREJO\" + Arq) Then
            TamVar = FileLen("F:\VAREJO\" + Arq)
        End If
        If ArquivExiste("F:\VENDAS\" + Arq) Then
            TamVen = FileLen("F:\VENDAS\" + Arq)
        End If
        If TamVar <> TamVen Then
            If TamVar = 0 Or TamVen = 0 Then
                If TamVar = 0 Then
                    Ms = Ms + Arq + " VAREJO NÃO EXISTE ..." + Chr(13)
                    OKK = False
                    GoTo 10
                End If
                If TamVen = 0 Then
                    Ms = Ms + Arq + " VENDAS NÃO EXISTE ..." + Chr(13)
                    OKK = False
                    GoTo 10
                End If
            End If
            If TamVar <> 0 Or TamVen <> 0 Then
                Ms = Ms + Arq + " VAREJO/VENDAS TAMANHO DIFERENTE" + Chr(13)
                OKK = False
                GoTo 10
            End If
        End If
10
    Next A
    If OKK = False Then
        MsgBox Ms, vbExclamation, "Atenção ! ! !"
    End If
    '****************************************************************************************************************************
    ImportarOutTxt
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Call SqlLdrCtl(CaminhoOracle, "VendaEcf", "C:\LINNER\ControlVendaEcf.Txt", 1, False)
    Call SqlLdrCtl(CaminhoOracle, "VendaEcfProd", "C:\LINNER\ControlVendaEcfProd.Txt", 2, False)
    Call SqlLdrCtl(CaminhoOracle, "VendaEcfItem", "C:\LINNER\ControlVendaEcfItem.Txt", 3, False)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Importando Registro"
    LblMsn.Caption = "SELECIONADO REGISTROS"
    DoEvents
    '****************************************************************************************************************************
    Termometro1.Value = 0
    Termometro2.Value = 0
    '****************************************************************************************************************************
    LblTermometro1.Visible = True
    LblTermometro2.Visible = True
    Termometro1.Visible = True
    Termometro2.Visible = True
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaEcf("Registro")) Then
        Registro = TblWorkEmp("Empresa") + "000000"
    Else
        Registro = CStr(Val(TblVendaEcf("Registro")))
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Ecf,Codigo,"
    SQL = SQL + " SUM(Quantidade) AS Quantidade,"
    SQL = SQL + " SUM(Total) AS Total"
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaOut"
    SQL = SQL + " GROUP BY Ecf,Codigo"
    SQL = SQL + " ORDER BY Ecf,Codigo"
    Set TblConsOut = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsOut.EOF) Then
        Ecf = ""
        TblConsOut.MoveFirst
        While Not (TblConsOut.EOF)
            Termometro2.Value = Termometro2.Value + 1
            '********************************************************************************************************************
            If Ecf <> TblConsOut("Ecf") Then
                Ecf = TblConsOut("Ecf")
                '****************************************************************************************************************
                Registro = Registro + 1
                '****************************************************************************************************************
                GoSub GeraHead
                LblMsn = "Importando Registro : " + Registro + "     Empresa : " + Empresa + "     Ecf  : " + Ecf
                GoSub GeraItem
                DoEvents
                Termometro1.Value = Termometro1.Value + 1
                '****************************************************************************************************************
                SQL = "SELECT COUNT(*) FROM (" + Chr(13)
                SQL = SQL + " SELECT Ecf,Codigo," + Chr(13)
                SQL = SQL + " SUM(Quantidade) AS Quantidade," + Chr(13)
                SQL = SQL + " SUM(Total) AS Total" + Chr(13)
                SQL = SQL + " FROM  VendaOut " + Chr(13)
                SQL = SQL + " WHERE  Codigo <> " + MSqlStr("00000-0") + Chr(13)
                SQL = SQL + " AND    Ecf = " + MSqlStr(Ecf) + Chr(13)
                SQL = SQL + " GROUP BY Ecf,Codigo" + Chr(13)
                SQL = SQL + " ORDER BY Ecf,Codigo" + Chr(13)
                SQL = SQL + " )"
                Set TblConsCount = AbreTabela.SqlSELECT(SQL)
                Termometro2.Value = 0
                Termometro2.Max = TblConsCount(0)
                Set TblConsCount = Nothing
                '****************************************************************************************************************
                Me.Caption = "Importando Registro : " + Registro + "     Empresa : " + Empresa + "     Ecf  : " + Ecf + "     Ajustando Cancelamentos e Descontos"
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            Produto = TblConsOut("Codigo")
            Quantidade = TblConsOut("Quantidade")
            If Quantidade = 0 Then Quantidade = 1
            Custo = TblConsOut("Total")
            Unitario = MVal(Custo) / MVal(Quantidade)
            Total = TblConsOut("Total")
            '********************************************************************************************************************
            GoSub GeraProduto
            '********************************************************************************************************************
            Me.Caption = "Importando Registro : " + Registro + "     Empresa : " + Empresa + "     Ecf  : " + Ecf + "     Produto  : " + Produto
            '********************************************************************************************************************
            TblConsOut.MoveNext
        Wend
    End If
    Set TblConsOut = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    LblTermometro1.Visible = False
    LblTermometro2.Visible = False
    Termometro1.Visible = False
    Termometro2.Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Close #1
    Close #2
    Close #3
    '****************************************************************************************************************************
    Me.Caption = "Aguarde !!! " + "Exportando Heard ..."
    LblMsn = Caption: DoEvents
    '****************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\ControlVendaEcf.Txt")
    '****************************************************************************************************************************
    Me.Caption = "Aguarde !!! " + "Exportando Produtos  ..."
    LblMsn = Caption: DoEvents
    '****************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\ControlVendaEcfProd.Txt")
    '****************************************************************************************************************************
    Me.Caption = "Aguarde !!! " + "Exportando Produtos Resumo Fiscal ..."
    LblMsn = Caption: DoEvents
    '****************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\ControlVendaEcfItem.Txt")
    '****************************************************************************************************************************
    SQL = "SELECT Registro,Ecf FROM  VendaEcf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + "AND  Data = " + MSqlDat(TblWorkEmp("Data"))
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaEcf.EOF) Then
        TblVendaEcf.MoveFirst
        While Not (TblVendaEcf.EOF)
            Ecf = TblVendaEcf("Ecf")
            Registro = TblVendaEcf("Registro")
            '********************************************************************************************************************
            SQL = "SELECT * FROM  " + Usuariooracle + ".VendaOutX"
            SQL = SQL + " WHERE Ecf = " + MSqlStr(Ecf)
            Set TblVendaOutX = AbreTabela.SqlSELECT(SQL)
            If Not (TblVendaOutX.EOF) Then
                Tot02 = TblVendaOutX("Totalizador02")    ' 2,16%
                Tot03 = TblVendaOutX("Totalizador03")    ' 3,10%
                Tot07 = TblVendaOutX("Totalizador07")
                Tot08 = TblVendaOutX("Totalizador08")    ' 8,40%
                Tot12 = TblVendaOutX("Totalizador12")
                Tot18 = TblVendaOutX("Totalizador18")
                Tot25 = TblVendaOutX("Totalizador25")
                '********************************************************************************************************************
                TotIsentas = TblVendaOutX("TotalizadorIsentas") + TblVendaOutX("TotalizadorNaoTributados")
                TotOutras = TblVendaOutX("TotalizadorOutras")
                TotSubstituicao = TblVendaOutX("TotalizadorSubstituicao")
                TotNaoTributados = 0
                TotDescontos = TblVendaOutX("TotalizadorDescontos")
                TotDescontosRat = TblVendaOutX("TotalizadorDescontos")
                TotCancelamentos = TblVendaOutX("TotalizadorCancelamentos")
                TotAcrescimos = TblVendaOutX("TotalizadorAcrescimos")
                '********************************************************************************************************************
                TotServicos = TblVendaOutX("TotalizadorServicos")
                '********************************************************************************************************************
                If Tot02 + Tot03 + Tot07 + Tot08 + Tot12 + Tot18 + Tot25 + TotIsentas + TotOutras + TotSubstituicao + TotNaoTributados + TotServicos > 0 Then
                    LeituraZ = True
                Else
                    LeituraZ = False
                End If
            Else
                LeituraZ = False
            End If
            Set TblVendaOutX = Nothing
            '********************************************************************************************************************
            If CaminhoCliente = "SAVEG" Then
                CodTot07 = "15827-5"              '  7%
                CodTot08 = "30008-0"              '  8,40%
                CodTot12 = "03041-4"              ' 12%
                CodTot18 = "03599-8"              ' 18%"
                CodTot25 = "03042-2"              ' 25%
                CodTotIsentas = "03598-0"         ' Isento
                CodTotSubstituicao = "02948-3"    ' ST
                CodTotNaoTributados = "03598-0"   ' NAO TRIB
                CodTotServico = "30768-8"         ' SERVIÇOS
                CodTotServico = "30008-0"         ' SERVIÇOS
            Else
                CodTot02 = "30006-3"              '  2,16%
                CodTot03 = "30007-1"              '  3,10%
                CodTot07 = "30002-0"              '  7%
                CodTot08 = "30008-0"              '  8,40%
                CodTot12 = "30003-9"              ' 12%
                CodTot18 = "30001-2"              ' 18%"
                CodTot25 = "30004-7"              ' 25%
                CodTotIsentas = "30000-4"         ' Isento
                CodTotSubstituicao = "30005-5"    ' ST
                CodTotNaoTributados = "30000-4"   ' NAO TRIB
                CodTotOutras = "30010-1"          ' GARANTIDO OUTRAS
            End If
            '********************************************************************************************************************
            If LeituraZ = True Then
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot02) + ", Total =  " + MSqlNum(Tot02) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot02): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot03) + ", Total =  " + MSqlNum(Tot03) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot03): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot07) + ", Total =  " + MSqlNum(Tot07) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot07): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot08) + ", Total =  " + MSqlNum(Tot08) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot08): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot12) + ", Total =  " + MSqlNum(Tot12) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot12): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot18) + ", Total =  " + MSqlNum(Tot18) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot18): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot25) + ", Total =  " + MSqlNum(Tot25) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot25): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(MVal(TotIsentas) + MVal(TotalizadorNaoTributados)) + ", Total =  " + MSqlNum(MVal(TotIsentas) + MVal(TotalizadorNaoTributados)) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTotIsentas): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(TotSubstituicao) + ", Total =  " + MSqlNum(TotSubstituicao) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTotSubstituicao): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(TotServicos) + ", Total =  " + MSqlNum(TotServicos) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTotServico): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(TotOutras) + ", Total =  " + MSqlNum(TotOutras) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTotOutras): AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " SELECT COUNT(*) " + Chr(13)
                SQL = SQL + " FROM VendaEcfItem " + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                Regs = TblCons(0)
                Set TblCons = Nothing
                RegsDesc = TotDescontos
            Else
                SQL = "SELECT * FROM ("
                SQL = SQL + "         SELECT ROWID " + Chr(13)
                SQL = SQL + "         FROM VendaEcfItem " + Chr(13)
                SQL = SQL + "         WHERE Registro = " + MSqlStr(Registro) + Chr(13)
                SQL = SQL + "         ORDER BY Total DESC" + Chr(13)
                SQL = SQL + "         )"
                SQL = SQL + " WHERE ROWNUM = 1"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = " + MSqlNum(TotDescontos) + ", Total =  Total - " + MSqlNum(TotDescontos) + " WHERE ROWID = " + MSqlStr(TblCons("ROWID"))
                AbreTabela.SqlSELECT (SQL)
                Set TblCons = Nothing
            End If
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcf  SET Cancelado = " + MSqlNum(TotCancelamentos) + " WHERE Registro = " + MSqlStr(Registro): AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcf  SET Desconto = " + MSqlNum(TotDescontos - TotDescontosRat) + " WHERE Registro = " + MSqlStr(Registro): AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcf  SET DescontoRateio = " + MSqlNum(TotDescontosRat) + " WHERE Registro = " + MSqlStr(Registro): AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblVendaEcf.MoveNext
        Wend
    End If
    Set TblVendaEcf = Nothing
    Exit Sub
    '****************************************************************************************************************************
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD *************************************************************************
    '****************************************************************************************************************************
    Data = TblWorkEmp("Data")
    Empresa = TblWorkEmp("Empresa")
    Associado = "0000"
    GemsOk = ""
    EstoqueOk = ""
    CANCELADOOK = ""
    BloqueioFinal = ""
    RegContabil = ""
    GemsOk = ""
    GerencialOk = ""
    '****************************************************************************************************************************
    Icms = 0
    IcmsSt = 0
    BaseIcms = 0
    BaseIcmsSt = 0
    ValorContabil = 0
    ValorTotal = 0
    Desconto = 0
    DESCONTORAT = 0
    '****************************************************************************************************************************
    TipoMovimento = "001"
    '****************************************************************************************************************************
    Cfop = "5102"
    '****************************************************************************************************************************
    UsuarioCadastro = Usuariooracle
    Observacao = "GERADO BASE RESUMO ECF DO DIA"
    '****************************************************************************************************************************
    SQL = "SELECT * FROM  " + Usuariooracle + ".VendaOutX"
    SQL = SQL + " WHERE Ecf = " + MSqlStr(Ecf)
    Set TblVendaOutX = AbreTabela.SqlSELECT(SQL)
    Inicial = TblVendaOutX("Inicial")
    Final = TblVendaOutX("Final")
    Cancelado = TblVendaOutX("Cancelado")
    DESCONTORAT = TblVendaOutX("TotalizadorDescontosRat")
    Set TblVendaOutX = Nothing
    '****************************************************************************************************************************
    If Ecf > 50 Then
        '************************************************************************************************************************
        Inicial = "000000"
        Final = "000000"
        '************************************************************************************************************************
        Cancelado = "0"
        BaseIcms = "0"
        Icms = "0"
        ValorContabil = "0"
        Desconto = "0"
        DESCONTORAT = "0"
        BaseIcmsSt = "0"
        IcmsSt = "0"
        ValorTotal = "0"
        '************************************************************************************************************************
        GerencialOk = "X"
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SqlLdrBuf = 1
    For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
        '************************************************************************************************************************
        '***************************************** ECF **************************************************************************
        '************************************************************************************************************************
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = MFormat(Registro, "########"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Empresa") Then SqlLdrCpo = MFormat(Empresa, "##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Data") Then SqlLdrCpo = MFormat(Data, "##/##/####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("TipoMovimento") Then SqlLdrCpo = MFormat(TipoMovimento, "###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cfop") Then SqlLdrCpo = MFormat(Cfop, "####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Ecf") Then SqlLdrCpo = MFormat(Ecf, "##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Desconto") Then SqlLdrCpo = MFormat(Desconto, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DescontoRateio") Then SqlLdrCpo = MFormat(DESCONTORAT, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorContabil") Then SqlLdrCpo = MFormat(ValorContabil, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorTotal") Then SqlLdrCpo = MFormat(ValorTotal, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Observacao") Then SqlLdrCpo = Observacao: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Icms") Then SqlLdrCpo = MFormat(Icms, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcms") Then SqlLdrCpo = MFormat(BaseIcms, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("EstoqueOK") Then SqlLdrCpo = EstoqueOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CanceladoOk") Then SqlLdrCpo = CANCELADOOK: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("UsuarioCadastro") Then SqlLdrCpo = UsuarioCadastro: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsST") Then SqlLdrCpo = MFormat(IcmsSt, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcmsST") Then SqlLdrCpo = MFormat(BaseIcmsSt, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("RegFiscal") Then SqlLdrCpo = RegFiscal: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ConferidoOk") Then SqlLdrCpo = ConferidoOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cancelado") Then SqlLdrCpo = MFormat(Cancelado, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Inicial") Then SqlLdrCpo = MFormat(Inicial, "######"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Final") Then SqlLdrCpo = MFormat(Final, "######"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BloqueioFinal") Then SqlLdrCpo = BloqueioFinal: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("GemsOK") Then SqlLdrCpo = GemsOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("GerencialOk") Then SqlLdrCpo = GerencialOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("RegContabil") Then SqlLdrCpo = RegContabil: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Comissao") Then SqlLdrCpo = MFormat(0, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorGlobal") Then SqlLdrCpo = MFormat(0, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Associado") Then SqlLdrCpo = MFormat(Associado, "####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("GemsGerencialOk") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
1000
    Next SqlLdrCol
    '****************************************************************************************************************************
    MsListaLinha = MsListaLinha + "Ecf:" + Ecf + " DIA:" + Left(CStr(Data), 2) + "  " + Registro
    If Len(MsListaLinha) > 6 Then
        MsLista = MsLista + MsListaLinha + Chr(13)
        MsListaLinha = ""
    Else
        MsListaLinha = MsListaLinha + "  "
    End If
    '****************************************************************************************************************************
    Return
GeraProduto:
    '****************************************************************************************************************************
    '********************************************* ECF PROD  ********************************************************************
    '****************************************************************************************************************************
    If Quantidade = 0 Then Return
    '****************************************************************************************************************************
    SqlLdrBuf = 2
    For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = MFormat(Registro, "########"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Produto") Then SqlLdrCpo = Produto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Quantidade") Then SqlLdrCpo = MFormat(Quantidade, "99999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unitario") Then SqlLdrCpo = MFormat(Unitario, "9999999999#.####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Total") Then SqlLdrCpo = MFormat(Total, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
2000
    Next SqlLdrCol
    '****************************************************************************************************************************
    Return
GeraItem:
    For A = 1 To 20
        TotValor(A) = 0
    Next A
    '****************************************************************************************************************************
    SQL = "SELECT Depto,"
    SQL = SQL + " SUM(Total) AS Total"
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaOut"
    SQL = SQL + " WHERE Ecf = " + MSqlStr(Ecf)
    SQL = SQL + " GROUP BY Depto"
    SQL = SQL + " ORDER BY Depto"
    Set TblConsOutDepto = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsOutDepto.EOF) Then
        TblConsOutDepto.MoveFirst
        While Not (TblConsOutDepto.EOF)
            DeptoCod = TblConsOutDepto("Depto")
            Total = TblConsOutDepto("Total")
            If CaminhoCliente = "SAVEG" Then
                If DeptoCod = "00" Then TotValor(1) = TotValor(1) + Total:    ProValor(1) = "03599-8"    ' 18%"
                If DeptoCod = "01" Then TotValor(1) = TotValor(1) + Total:    ProValor(1) = "03599-8"    ' 18%"
                If DeptoCod = "02" Then TotValor(2) = TotValor(2) + Total:    ProValor(2) = "15827-5"    '  7%
                If DeptoCod = "03" Then TotValor(3) = TotValor(3) + Total:    ProValor(3) = "03041-4"    ' 12%
                If DeptoCod = "04" Then TotValor(4) = TotValor(4) + Total:    ProValor(4) = "03042-2"    ' 25%
                If DeptoCod = "11" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "03598-0"   ' NAO TRIB
                If DeptoCod = "12" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "03598-0"   ' ISENTO
                If DeptoCod = "13" Then TotValor(13) = TotValor(13) + Total:  ProValor(13) = "02948-3"   ' ST
                If DeptoCod = "18" Then TotValor(1) = TotValor(1) + Total:    ProValor(1) = "03599-8"    ' 18%
                If DeptoCod = "50" Then TotValor(16) = TotValor(16) + Total:  ProValor(16) = "30008-0"   ' 8.40%
                If DeptoCod = "51" Then TotValor(20) = TotValor(20) + Total:  ProValor(11) = "30768-8"   ' OUTRAS/SERVICO
            Else
                SQL = "SELECT Tributacao FROM CadProdutoDepartamento WHERE Totalizador = " + MSqlStr(DeptoCod)
                Set TblConsDeptoTrib = AbreTabela.SqlSELECT(SQL)
                If TblConsDeptoTrib.EOF Then
                    Tributacao = "5"
                Else
                    Tributacao = TblConsDeptoTrib("Tributacao")
                End If
                Set TblConsDeptoTrib = Nothing
                '****************************************************************************************************************
                If EmpresaTipo = "M" And Tributacao <= "4" Then
                    If EmpresaAliquota = 2.16 Then Tributacao = "8"
                    If EmpresaAliquota = 3.1 Then Tributacao = "9"
                End If
                '****************************************************************************************************************
                If Tributacao = "1" Then TotValor(1) = TotValor(1) + Total:    ProValor(1) = "30001-2"    ' 18%"
                If Tributacao = "2" Then TotValor(2) = TotValor(2) + Total:    ProValor(2) = "30002-0"    '  7%
                If Tributacao = "3" Then TotValor(3) = TotValor(3) + Total:    ProValor(3) = "30003-9"    ' 12%
                If Tributacao = "4" Then TotValor(4) = TotValor(4) + Total:    ProValor(4) = "30004-7"    ' 25%
                If Tributacao = "5" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "30000-4"   ' NAO TRIB
                If Tributacao = "6" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "30000-4"   ' ISENTO
                If Tributacao = "7" Then TotValor(13) = TotValor(13) + Total:  ProValor(13) = "30005-5"   ' ST
                If Tributacao = "8" Then TotValor(14) = TotValor(14) + Total:  ProValor(14) = "30006-3"   ' 2.16%
                If Tributacao = "9" Then TotValor(15) = TotValor(15) + Total:  ProValor(15) = "30007-1"   ' 3.10%
                If Tributacao = "R" Then TotValor(16) = TotValor(16) + Total:  ProValor(16) = "30008-0"   ' 8.40%
                If Tributacao = "S" Then TotValor(20) = TotValor(20) + Total:  ProValor(20) = "30009-8"   ' OUTRAS/SERVICO
                If Tributacao = "G" Then TotValor(21) = TotValor(21) + Total:  ProValor(21) = "30010-1"   ' OUTRAS/GARANTIDO
            End If
            TblConsOutDepto.MoveNext
        Wend
        Set TblConsOutDepto = Nothing
    End If
    For A = 1 To 20
        If TotValor(A) > 0 Then
            Total = TotValor(A)
            Produto = ProValor(A)
            '********************************************************************************************************************
            SQL = "SELECT Nome,Unidade, Situacao, CustoFinal , Ipi, Icm, Departamento,Decreto FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Set TblCons = Nothing
                Return
            End If
            '********************************************************************************************************************
            Unidade = "UN"
            STributaria = TblCons("Situacao")
            Departamento = TblCons("Departamento")
            Decreto = TblCons("Decreto")
            Situacao = TblCons("Situacao")
            Nome = TblCons("Nome")
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
            Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
            TipoSTrib = TblConsLivSTributaria("Tipo")
            If TipoSTrib <> "ST" Then
                Chave = Decreto + "-" + UF + "-" + Cfop
            Else
                If Right(Cfop, 3) = "152" Then
                    Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "409"
                Else
                    Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "411"
                End If
            End If
            '********************************************************************************************************************
            SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If TblConsDecreto.EOF Then
                DoEvents
                Ms = Produto + " " + Nome + Chr(13) + Chr(13)
                Ms = Ms + "Não existe a CHAVE " + Chave + Chr(13) + Chr(13)
                Ms = Ms + " no Departamentos Fiscais/Decretos"
                MsgBox UCase(Ms), vbCritical, "Atenção ! ! !"
                DoEvents
                Icms = 0
                BasedeCalculoIcms = 0
                BasedeCalculoIpi = 0
                Reducao = 0
            Else
                Icms = TblConsDecreto("IcmsAliquota")
                BasedeCalculoIcms = TblConsDecreto("IcmsBase")
                Reducao = 100 - BasedeCalculoIcms
            End If
            '********************************************************************************************************************
            'NAO CALCULA REDUÇÃO
            '********************************************************************************************************************
            Reducao = 0
            Total = Int(Total * 100 + 0.5) / 100
            Unitario = Total
            Quantidade = 1
            PisBase = 0
            Pis = 0
            CofinsBase = 0
            Cofins = 0
            CofinsBase = 0
            '********************************************************************************************************************
            Set TblConsDecreto = Nothing
            '********************************************************************************************************************
            If LeituraZ = False Then
                Desconto = 0
                DESCONTORAT = 0
                Total = Unitario
            End If
            '********************************************************************************************************************
            SqlLdrBuf = 3
            '************************************************************************************************************************
            '***************************************** ECF ITEM *********************************************************************
            '************************************************************************************************************************
            For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = MFormat(Registro, "########"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Produto") Then SqlLdrCpo = Produto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Quantidade") Then SqlLdrCpo = MFormat(Quantidade, "99999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unitario") Then SqlLdrCpo = MFormat(Unitario, "9999999999#.####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Icms") Then SqlLdrCpo = MFormat(Icms, "99#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Desconto") Then SqlLdrCpo = MFormat(Desconto, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcms") Then SqlLdrCpo = MFormat(BaseIcms, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Reducao") Then SqlLdrCpo = MFormat(Reducao, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Custo") Then SqlLdrCpo = MFormat(Custo, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Nome") Then SqlLdrCpo = Nome: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unidade") Then SqlLdrCpo = Unidade: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Total") Then SqlLdrCpo = MFormat(Total, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Sequencia") Then SqlLdrCpo = MFormat(0, "##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("PisBase") Then SqlLdrCpo = MFormat(PisBase, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Pis") Then SqlLdrCpo = MFormat(PisBase, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CofinsBase") Then SqlLdrCpo = MFormat(CofinsBase, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cofins") Then SqlLdrCpo = MFormat(Cofins, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Decreto") Then SqlLdrCpo = Vinculo_ProdutoDecreto(Produto, Data): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                '********************************************************************************************************************
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcmsSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorIcmsSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                '********************************************************************************************************************
3000
            Next SqlLdrCol
            '********************************************************************************************************************
        End If
    Next A
    Return
End Sub
Private Sub ImportarOut2()
    Dim Ecf As String
    Dim TotValor(20) As Double
    Dim ProValor(20) As String
    Dim Dept As Integer
    Dim Depto As Integer
    Dim NumEcf As Integer
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = Format(CDate(TblWorkEmp("Data")), "DDMMYY"): Mascara
    SQL = "SELECT Count(*) FROM VendaEcf"
    SQL = SQL + " WHERE Data = " + MascRetSql
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        MsgBox "Existem " + CStr(TblCons(0)) + " Lançamentos nesta data" + Chr(13) + Chr(13) + "Impossivel carregar novamente ...", vbExclamation, "Atenção  ! ! !"
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDbf(99) As Variant
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    DatBase = Format(CDate(TblWorkEmp("Data")), "DDMMYY")
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Confirme a importação da Movimentação das Vendas das EcfS" + Chr(13) + Chr(13) + "         Empresa : " + TblWorkEmp("Empresa") + "      -       " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + "  ????", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then Unload Me: Exit Sub
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    ImportarOutTxt
    '****************************************************************************************************************************
    SQL = "SELECT Ecf,Codigo,"
    SQL = SQL + " SUM(Quantidade) AS Quantidade,"
    SQL = SQL + " SUM(Total) AS Total"
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaOut"
    SQL = SQL + " GROUP BY Ecf,Codigo"
    SQL = SQL + " ORDER BY Ecf,Codigo"
    Set TblConsOut = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsOut.EOF) Then
        Ecf = ""
        TblConsOut.MoveFirst
        While Not (TblConsOut.EOF)
            If Ecf <> TblConsOut("Ecf") Then
                Ecf = TblConsOut("Ecf")
                GoSub GeraHead
                LblMsn = "Importando Registro : " + Registro + "     Empresa : " + Empresa + "     Ecf  : " + Ecf
                GoSub GeraItem
                DoEvents
            End If
            '********************************************************************************************************************
            Produto = TblConsOut("Codigo")
            Quantidade = TblConsOut("Quantidade")
            If Quantidade = 0 Then Quantidade = 1
            Custo = TblConsOut("Total")
            Unitario = MVal(Custo) / MVal(Quantidade)
            '********************************************************************************************************************
            GoSub GeraProduto
            '********************************************************************************************************************
            Me.Caption = "Importando Registro : " + Registro + "     Empresa : " + Empresa + "     Ecf  : " + Ecf + "     Produto  : " + Produto
            '********************************************************************************************************************
            TblConsOut.MoveNext
        Wend
    End If
    Set TblConsOut = Nothing
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD PEDIDO ******************************************************************
    '****************************************************************************************************************************
    Data = TblWorkEmp("Data")
    Empresa = TblWorkEmp("Empresa")
    GemsOk = ""
    CANCELADOOK = ""
    '****************************************************************************************************************************
    Icms = 0
    IcmsSt = 0
    BaseIcms = 0
    BaseIcmsSt = 0
    ValorContabil = 0
    ValorTotal = 0
    '****************************************************************************************************************************
    TipoMovimento = "001"
    '****************************************************************************************************************************
    Cfop = "5102"
    '****************************************************************************************************************************
    UsuarioCadastro = Usuariooracle
    Observacao = "GERADO BASE RESUMO ECF DO DIA"
    '****************************************************************************************************************************
    SQL = "SELECT * FROM  " + Usuariooracle + ".VendaOutX"
    SQL = SQL + " WHERE Ecf = " + MSqlStr(Ecf)
    Set TblVendaOutX = AbreTabela.SqlSELECT(SQL)
    Inicial = TblVendaOutX("Inicial")
    Final = TblVendaOutX("Final")
    Cancelado = TblVendaOutX("Cancelado")
    Set TblVendaOutX = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaEcf("Registro")) Then
        Registro = Empresa + "000001"
    Else
        Registro = CStr(Val(TblVendaEcf("Registro")) + 1)
    End If
    MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = Ecf: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Inicial": CpoTxt(NCpo) = Inicial: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Final": CpoTxt(NCpo) = Final: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cancelado": CpoTxt(NCpo) = Cancelado: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "GemsOK": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CANCELADOOK: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsST": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsST": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
    '****************************************************************************************************************************
    '********************************************* MULTIUSUARIO *****************************************************************
    '****************************************************************************************************************************
    Mult = False
10
    SQL = "SELECT * FROM VendaEcf WHERE Registro = " + MSqlStr(Registro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Mult = True
        Registro = CStr(Val(Registro) + 1)
        MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
        GoTo 10
    End If
    Set TblCons = Nothing
    SQL = "INSERT INTO VendaEcf(" + Chr(13)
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
    '****************************************************************************************************************************
    MsListaLinha = MsListaLinha + "Ecf:" + Ecf + " DIA:" + Left(CStr(Data), 2) + "  " + Registro
    'If Len(MsListaLinha) > 60 Then
    If Len(MsListaLinha) > 6 Then
        MsLista = MsLista + MsListaLinha + Chr(13)
        MsListaLinha = ""
    Else
        MsListaLinha = MsListaLinha + "  "
    End If
    '****************************************************************************************************************************
    Return
GeraProduto:
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If Quantidade = 0 Then Return
    SQL = "SELECT Codigo FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
    Set TblConsProd = AbreTabela.SqlSELECT(SQL)
    If TblConsProd.EOF Then
        MsgBox "PRODUTO " + Produto + " EXISTE NO DBF E NÃO EXISTE NO CADPRODUTO", vbCritical, "Atenção ! ! !"
        Set TblConsProd = Nothing
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    Set TblConsProd = Nothing
    '****************************************************************************************************************************
    SQL = " INSERT INTO VendaEcfProd(" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " Quantidade," + Chr(13)
    SQL = SQL + " Unitario," + Chr(13)
    SQL = SQL + " Total)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                       'Registro
    SQL = SQL + MSqlStr(Produto) + "," + Chr(13)               'Produto
    MascTip = "99999999#.###": MascCpo = Quantidade: Mascara            'Quantidade
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Unitario: Mascara             'Unitario
    SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = Custo: Mascara                'Total
    SQL = SQL + MSqlStr(MascRet) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Return
GeraItem:
    For A = 1 To 20
        TotValor(A) = 0
    Next A
    '****************************************************************************************************************************
    SQL = "SELECT Depto,"
    SQL = SQL + " SUM(Total) AS Total"
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaOut"
    SQL = SQL + " WHERE Ecf = " + MSqlStr(Ecf)
    SQL = SQL + " GROUP BY Depto"
    SQL = SQL + " ORDER BY Depto"
    Set TblConsOutDepto = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsOutDepto.EOF) Then
        TblConsOutDepto.MoveFirst
        While Not (TblConsOutDepto.EOF)
            DeptoCod = TblConsOutDepto("Depto")
            Total = TblConsOutDepto("Total")
            If CaminhoCliente = "SAVEG" Then
                If DeptoCod = "00" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "03598-0"   ' Isento
                If DeptoCod = "01" Then TotValor(1) = TotValor(1) + Total:    ProValor(1) = "03599-8"    ' 18%"
                If DeptoCod = "02" Then TotValor(2) = TotValor(2) + Total:    ProValor(2) = "15827-5"    '  7%
                If DeptoCod = "03" Then TotValor(3) = TotValor(3) + Total:    ProValor(3) = "03041-4"    ' 12%
                If DeptoCod = "04" Then TotValor(4) = TotValor(4) + Total:    ProValor(4) = "03042-2"    ' 25%
                If DeptoCod = "11" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "03598-0"   ' NAO TRIB
                If DeptoCod = "12" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "03598-0"   ' Isento
                If DeptoCod = "13" Then TotValor(13) = TotValor(13) + Total:  ProValor(13) = "02948-3"   ' ST
                If DeptoCod = "18" Then TotValor(1) = TotValor(1) + Total:    ProValor(1) = "03599-8"    ' 18%
                If DeptoCod = "51" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "03598-0"   ' Isento
            End If
            TblConsOutDepto.MoveNext
        Wend
        Set TblConsOutDepto = Nothing
    End If
    For A = 1 To 20
        If TotValor(A) > 0 Then
            Total = TotValor(A)
            Produto = ProValor(A)
            '********************************************************************************************************************
            SQL = "SELECT Nome,Unidade, Situacao, CustoFinal , Ipi, Icm, Departamento,Decreto FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Set TblCons = Nothing
                Return
            End If
            '********************************************************************************************************************
            Unidade = "UN"
            STributaria = TblCons("Situacao")
            Departamento = TblCons("Departamento")
            Decreto = TblCons("Decreto")
            Situacao = TblCons("Situacao")
            Nome = TblCons("Nome")
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
            Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
            TipoSTrib = TblConsLivSTributaria("Tipo")
            If TipoSTrib <> "ST" Then
                Chave = Decreto + "-" + UF + "-" + Cfop
            Else
                If Right(Cfop, 3) = "152" Then
                    Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "409"
                Else
                    Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "411"
                End If
            End If
            '********************************************************************************************************************
            SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If TblConsDecreto.EOF Then
                DoEvents
                Ms = Produto + " " + Nome + Chr(13) + Chr(13)
                Ms = Ms + "Não existe a CHAVE " + Chave + Chr(13) + Chr(13)
                Ms = Ms + " no Departamentos Fiscais/Decretos"
                MsgBox UCase(Ms), vbCritical, "Atenção ! ! !"
                DoEvents
                Icms = 0
                BasedeCalculoIcms = 0
                BasedeCalculoIpi = 0
                Reducao = 0
            Else
                Icms = TblConsDecreto("IcmsAliquota")
                BasedeCalculoIcms = TblConsDecreto("IcmsBase")
                Reducao = 100 - BasedeCalculoIcms
            End If
            '********************************************************************************************************************
            'NAO CALCULA REDUÇÃO
            '********************************************************************************************************************
            Reducao = 0
            Total = Int(Total * 100 + 0.5) / 100
            Quantidade = 1
            '********************************************************************************************************************
            Set TblConsDecreto = Nothing
            '********************************************************************************************************************
            SQL = " INSERT INTO VendaEcfItem(" + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Produto," + Chr(13)
            SQL = SQL + " Nome," + Chr(13)
            SQL = SQL + " Unidade," + Chr(13)
            SQL = SQL + " Quantidade," + Chr(13)
            SQL = SQL + " Unitario," + Chr(13)
            SQL = SQL + " Total," + Chr(13)
            SQL = SQL + " Icms," + Chr(13)
            SQL = SQL + " Desconto," + Chr(13)
            SQL = SQL + " BaseIcms," + Chr(13)
            SQL = SQL + " Reducao," + Chr(13)
            SQL = SQL + " Custo," + Chr(13)
            SQL = SQL + " BaseIcmsSt," + Chr(13)
            SQL = SQL + " ValorIcmsSt)" + Chr(13)
            SQL = SQL + " VALUES(" + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                           'REGISTRO
            SQL = SQL + MSqlStr(Produto) + "," + Chr(13)                            'PRODUTO
            SQL = SQL + MSqlStr(Nome) + "," + Chr(13)                               'NOME
            SQL = SQL + MSqlStr(Unidade) + "," + Chr(13)                            'UNIDADE
            MascTip = "99999999#.###": MascCpo = Quantidade: Mascara                'QUANTIDADE
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "99999999#.####": MascCpo = Total: Mascara                    'UNITARIO
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "99999999#.####": MascCpo = Total: Mascara                    'TOTAL
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "99999999#.####": MascCpo = Icms: Mascara                     'ICMS
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "99999999#.####": MascCpo = "0": Mascara                      'Desconto
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "99999999#.####": MascCpo = Total: Mascara                    'BASEICMS
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "99999999#.####": MascCpo = "0": Mascara                      'REDUCAO
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            MascTip = "99999999#.###": MascCpo = Total: Mascara                     'CUSTO
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                  'BaseIcmsSt
            SQL = SQL + MSqlNum(0) + ")"                                            'ValorIcmsSt
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    Return
End Sub
Private Sub ImportarOutArj()
    If ImportarOk = False Then Exit Sub
    '****************************************************************************************************************************
    Dim ArqBat As String
    '****************************************************************************************************************************
    Arq = "F:\Vendas\O" + Format(TblWorkEmp("Data"), "DDMM") + TblWorkEmp("Empresa") + "C.Arj"
    ArqR = "F:\Vendas\O" + Format(TblWorkEmp("Data"), "DDMM") + TblWorkEmp("Empresa") + "R.Arj"
    '****************************************************************************************************************************
    ArqBat = "C:\Linner\EcfArj.Bat"
    '****************************************************************************************************************************
    Open ArqBat For Output As #1
    Print #1, "@Echo Off"
    Print #1, "Cls"
    Print #1, "CD \Integrado\" + CaminhoOracle
    Print #1, "MD Out"
    Print #1, "CD Out"
    Pasta = TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "DDMMAA")
    Print #1, "MD " + Pasta
    Print #1, "CD " + Pasta
    Print #1, "COPY F:\VENDAS\OUT??.Txt"
    Print #1, "DEL " + Arq
    Print #1, "F:\Util\ARJ M " + Arq + " F:\VENDAS\OUT??.Txt /Y"
    Print #1, "F:\Util\ARJ M " + ArqR + " F:\VAREJO\OUT??.Txt /Y"
    Print #1, "EXIT"
    Close #1
    '****************************************************************************************************************************
    Me.Hide
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja gerar agora o Arquivo : " + Arq + "  ?", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbYes Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        Call MShell(ArqBat, False)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
    End If
    Unload Me
End Sub
Private Sub ImportarOutArj2()
    If ImportarOk = False Then Exit Sub
    '****************************************************************************************************************************
    Dim ArqBat As String
    '****************************************************************************************************************************
    Arq = "F:\Vendas\O" + Format(TblWorkEmp("Data"), "DDMM") + TblWorkEmp("Empresa") + "C.Arj"
    ArqR = "F:\Vendas\O" + Format(TblWorkEmp("Data"), "DDMM") + TblWorkEmp("Empresa") + "R.Arj"
    '****************************************************************************************************************************
    ArqBat = "C:\Linner\EcfArj.Bat"
    '****************************************************************************************************************************
    Open ArqBat For Output As #1
    Print #1, "@Echo Off"
    Print #1, "Cls"
    Print #1, "DEL " + Arq
    Print #1, "F:\Util\ARJ M " + Arq + " F:\VENDAS\OUT??.Txt /Y"
    Print #1, "F:\Util\ARJ M " + ArqR + " F:\VAREJO\OUT??.Txt /Y"
    Print #1, "EXIT"
    Close #1
    '****************************************************************************************************************************
    Me.Hide
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Msg = MsgBox("Deseja gerar agora o Arquivo : " + Arq + "  ?", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbYes Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        Call MShell(ArqBat, True)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
    End If
    Unload Me
End Sub
Private Sub ImportarOutTxt()
    Dim IniPos(99) As Integer
    For NumEcf = 0 To 99
        Totalizador02(NumEcf) = 0 ' 2,16%
        Totalizador03(NumEcf) = 0 ' 3,10%
        Totalizador07(NumEcf) = 0
        Totalizador08(NumEcf) = 0 ' 8,40%
        Totalizador12(NumEcf) = 0
        Totalizador18(NumEcf) = 0
        Totalizador25(NumEcf) = 0
        TotalizadorIsentas(NumEcf) = 0
        TotalizadorOutras(NumEcf) = 0
        TotalizadorSubstituicao(NumEcf) = 0
        TotalizadorNaoTributados(NumEcf) = 0
        TotalizadorDescontos(NumEcf) = 0
        TotalizadorDescontosRat(NumEcf) = 0
        TotalizadorCancelamentos(NumEcf) = 0
        TotalizadorAcrescimos(NumEcf) = 0
        TotalizadorServicos(NumEcf) = 0
    Next NumEcf
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim ProdCompl(2000) As String
    Dim ProdComplQtd(2000) As Double
    Dim ProdComplItem As Integer
    Dim ProdComplOk As Boolean
    ProdComplOk = False
    '****************************************************************************************************************************
    SQL = "SELECT Item,Produto,Quantidade FROM CadProdutoAgruparCompl"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ProdComplItem = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ProdComplItem = ProdComplItem + 1
            ProdCompl(ProdComplItem) = TblCons("Item") + TblCons("Produto") + MFormat(TblCons("Quantidade"), "9999999#.###")
            ProdComplQtd(ProdComplItem) = 0
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Dim Codigos(20000) As String
    Dim Qtd(20000) As Single
    Dim QtdOk(20000) As Single
    Dim Vlr(20000) As Double
    Dim VlrOk(20000) As Double
    '****************************************************************************************************************************
    Dim SqlLdrBuf As Integer
    Dim SqlLdrCpo As String
    Dim SqlLdrCol As Integer
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + "." + "VendaOut"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + "." + "VendaOutX"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + "." + "VendaOut"
    SQL = SQL + "(EMPRESA    VARCHAR(2),"
    SQL = SQL + " CODIGO     VARCHAR(7),"
    SQL = SQL + " ECF        VARCHAR2(2),"
    SQL = SQL + " DEPTO      VARCHAR(2),"
    SQL = SQL + " QUANTIDADE NUMBER(10,3),"
    SQL = SQL + " TOTAL      NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + "." + "VendaOutX"
    SQL = SQL + "(ECF                      VARCHAR(2),"
    SQL = SQL + " INICIAL                  VARCHAR(6),"
    SQL = SQL + " FINAL                    VARCHAR(6),"
    SQL = SQL + " CANCELADO                NUMBER(16,4),"
    SQL = SQL + " Totalizador02            NUMBER(16,4)," ' 2,16%
    SQL = SQL + " Totalizador03            NUMBER(16,4)," ' 3,10%
    SQL = SQL + " Totalizador07            NUMBER(16,4),"
    SQL = SQL + " Totalizador08            NUMBER(16,4)," ' 8,40%
    SQL = SQL + " Totalizador12            NUMBER(16,4),"
    SQL = SQL + " Totalizador18            NUMBER(16,4),"
    SQL = SQL + " Totalizador25            NUMBER(16,4),"
    SQL = SQL + " TotalizadorIsentas       NUMBER(16,4),"
    SQL = SQL + " TotalizadorOutras        NUMBER(16,4),"
    SQL = SQL + " TotalizadorSubstituicao  NUMBER(16,4),"
    SQL = SQL + " TotalizadorNaoTributados NUMBER(16,4),"
    SQL = SQL + " TotalizadorDescontos     NUMBER(16,4),"
    SQL = SQL + " TotalizadorDescontosRat  NUMBER(16,4),"
    SQL = SQL + " TotalizadorCancelamentos NUMBER(16,4),"
    SQL = SQL + " TotalizadorAcrescimos    NUMBER(16,4),"
    SQL = SQL + " TotalizadorServicos      NUMBER(16,4))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Call SqlLdrCtl(Usuariooracle, "VendaOut", "C:\LINNER\Control.Txt", 3, True)
    '****************************************************************************************************************************
    Me.Caption = "Localizando o Vendas..."
    '****************************************************************************************************************************
    Termometro1.Value = 0
    Termometro1.Min = 0
    Termometro1.Max = 0
    '****************************************************************************************************************************
    LblTermometro1.Visible = True
    LblTermometro2.Visible = True
    Termometro1.Visible = True
    Termometro2.Visible = True
    '****************************************************************************************************************************
    For NumEcf = 1 To 99
        Arq = "F:\Vendas\Out" + MFormat(NumEcf, "##") + ".Txt"
        If ArquivExiste(Arq) Then
            Termometro1.Max = Termometro1.Max + 1
        End If
    Next NumEcf
    '****************************************************************************************************************************
    OutOk = 0
    Cancelado = 0
    '****************************************************************************************************************************
    LblTermometro1.Visible = True
    LblTermometro2.Visible = True
    Termometro1.Visible = True
    Termometro2.Visible = True
    '****************************************************************************************************************************
    ArqCht = "F:\CHT\" + TblWorkEmp("Empresa") + CStr(Format(TblWorkEmp("Data"), "DDMMYY")) + ".CHT"
    Open ArqCht For Output As #2
    '****************************************************************************************************************************
    For NumEcf = 1 To 99
        '************************************************************************************************************************
        Inicial = 0
        Final = 0
        Cancelado = 0
        PosMax = 0
        '************************************************************************************************************************
        Totalizador02(NumEcf) = 0 ' 2,16%
        Totalizador03(NumEcf) = 0 ' 3,10%
        Totalizador07(NumEcf) = 0
        Totalizador08(NumEcf) = 0 ' 8,40%
        Totalizador12(NumEcf) = 0
        Totalizador18(NumEcf) = 0
        Totalizador25(NumEcf) = 0
        TotalizadorIsentas(NumEcf) = 0
        TotalizadorOutras(NumEcf) = 0
        TotalizadorSubstituicao(NumEcf) = 0
        TotalizadorNaoTributados(NumEcf) = 0
        TotalizadorDescontos(NumEcf) = 0
        TotalizadorDescontosRat(NumEcf) = 0
        TotalizadorCancelamentos(NumEcf) = 0
        TotalizadorAcrescimos(NumEcf) = 0
        TotalizadorServicos(NumEcf) = 0
        UltimoVlrDesconto = 0
        DescontoCupom = 0
        '************************************************************************************************************************
        Arq = "F:\Vendas\Out" + MFormat(NumEcf, "##") + ".Txt"
        If ArquivExiste(Arq) Then
            '********************************************************************************************************************
            Me.Caption = "Totalizando Vendas ... ECF : " + MFormat(NumEcf, "##")
            LblMsn.Caption = "IMPORTAÇÃO DE CHECKOUTS" + vbCrLf + "ECF : " + MFormat(NumEcf, "##")
            DoEvents
            '********************************************************************************************************************
            OutOk = OutOk + 1
            Termometro1.Value = OutOk
            '********************************************************************************************************************
            Termometro2.Value = 0
            Termometro2.Max = FileLen(Arq)
            '********************************************************************************************************************
            Open Arq For Input As #1
            '********************************************************************************************************************
            OkData = False
            Inicial = 0
            Final = 0
            '********************************************************************************************************************
            For Ax = 1 To 20000
                Codigos(Ax) = ""
                Qtd(Ax) = 0
                QtdOk(Ax) = 0
                Vlr(Ax) = 0
                VlrOk(Ax) = 0
            Next Ax
            Pos = 0
            DescontoCupom = 0
            '********************************************************************************************************************
            For Ax = 0 To 99
                IniPos(Ax) = 0
            Next Ax
            '********************************************************************************************************************
            AnaLin = 0
            While Not (EOF(1))
                '****************************************************************************************************************
                Line Input #1, Wz
                AnaLin = AnaLin + 1
                '****************************************************************************************************************
                Termometro2.Value = Termometro2.Value + Len(Wz)
                '****************************************************************************************************************
                If Left(Wz, 1) = "2" And Mid(Wz, 30, 9) = "DIFERENCA" Then
                    Wz = Mid(WzAnterior, 1, 2) + "9990000000197 000000000000" + Mid(WzAnterior, 29, 19) + Mid(Wz, 48, 9) + Mid(WzAnterior, 57)
                    If WzAnterior = "" Then GoTo 3000
                    GoTo 2500
                End If
                '****************************************************************************************************************
                If Left(Wz, 1) = "2" And Mid(Wz, 30, 8) = "Desconto" Then
                    DescontoCupom = DescontoCupom + Abs(Val(Mid(Wz, 48, 9)))
                    TotalizadorDescontosRat(NumEcf) = TotalizadorDescontosRat(NumEcf) + Abs(Val(Mid(Wz, 48, 9)))
                    UltimoVlrDesconto = Abs(Val(Mid(Wz, 48, 9)))
                    GoTo 3000
                End If
                '****************************************************************************************************************
                If Left(Wz, 1) = "2" And Mid(Wz, 3, 13) = "0000000000000" And Mid(Wz, 17, 5) = "00000" Then
                    GoTo 3000
                End If
                '****************************************************************************************************************
                If Left(Wz, 13) = "43CHEQUE PRE:" Then
                    Print #2, Wz
                End If
                '****************************************************************************************************************
                If Left(Wz, 9) = "44CHEQUE:" Then
                    Print #2, Wz
                End If
                '****************************************************************************************************************
                If Left(Wz, 9) = "48CONV.CLI:" Then
                    Print #2, Wz
                End If
                '****************************************************************************************************************
                If Left(Wz, 2) = "91" Then
                   Ax = 0
                   For AALoop = 3 To Len(Trim(Wz)) Step 4
                       Aliq = Int(Mid(Wz, AALoop, 4) / 100)
                       If Aliq <> 0 Then Ax = Ax + 1
                       IniPos(Aliq) = (Ax - 1) * 15 + 3
                   Next AALoop
                End If
                '****************************************************************************************************************
                If Left(Wz, 2) = "92" Then
                    If IniPos(2) <> 0 Then Totalizador02(NumEcf) = MLimpaCpo(Mid(Wz, IniPos(2), 15), 0, True) / 100   ' 2,16%
                    If IniPos(3) <> 0 Then Totalizador03(NumEcf) = MLimpaCpo(Mid(Wz, IniPos(3), 15), 0, True) / 100   ' 3,10%
                    If IniPos(7) <> 0 Then Totalizador07(NumEcf) = MLimpaCpo(Mid(Wz, IniPos(7), 15), 0, True) / 100
                    If IniPos(8) <> 0 Then Totalizador08(NumEcf) = MLimpaCpo(Mid(Wz, IniPos(8), 15), 0, True) / 100   ' 8,40%
                    If IniPos(12) <> 0 Then Totalizador12(NumEcf) = MLimpaCpo(Mid(Wz, IniPos(12), 15), 0, True) / 100
                    If IniPos(18) <> 0 Then Totalizador18(NumEcf) = MLimpaCpo(Mid(Wz, IniPos(18), 15), 0, True) / 100
                    If IniPos(25) <> 0 Then Totalizador25(NumEcf) = MLimpaCpo(Mid(Wz, IniPos(25), 15), 0, True) / 100
                End If
                '****************************************************************************************************************
                If Left(Wz, 2) = "94" Then
                    TotalizadorIsentas(NumEcf) = MLimpaCpo(Mid(Wz, 3, 15), 0, True) / 100
                    TotalizadorOutras(NumEcf) = 0
                    TotalizadorSubstituicao(NumEcf) = MLimpaCpo(Mid(Wz, 18, 15), 0, True) / 100
                    TotalizadorNaoTributados(NumEcf) = MLimpaCpo(Mid(Wz, 33, 15), 0, True) / 100
                    TotalizadorDescontos(NumEcf) = MLimpaCpo(Mid(Wz, 48, 15), 0, True) / 100
                    TotalizadorCancelamentos(NumEcf) = MLimpaCpo(Mid(Wz, 63, 15), 0, True) / 100
                    TotalizadorAcrescimos(NumEcf) = MLimpaCpo(Mid(Wz, 78, 15), 0, True) / 100
                End If
                '****************************************************************************************************************
                If Left(Wz, 2) = "97" Then
                    TotalizadorServicos(NumEcf) = MLimpaCpo(Mid(Wz, 3, 15), 0, True) / 100
                    TotalizadorServicos(NumEcf) = TotalizadorServicos(NumEcf) + MLimpaCpo(Mid(Wz, 18, 15), 0, True) / 100
                    TotalizadorServicos(NumEcf) = TotalizadorServicos(NumEcf) + MLimpaCpo(Mid(Wz, 33, 15), 0, True) / 100
                    TotalizadorServicos(NumEcf) = TotalizadorServicos(NumEcf) + MLimpaCpo(Mid(Wz, 48, 15), 0, True) / 100
                    TotalizadorServicos(NumEcf) = TotalizadorServicos(NumEcf) + MLimpaCpo(Mid(Wz, 63, 15), 0, True) / 100
                    TotalizadorServicos(NumEcf) = TotalizadorServicos(NumEcf) + MLimpaCpo(Mid(Wz, 78, 15), 0, True) / 100
                End If
                '****************************************************************************************************************
                If Left(Wz, 10) = "8 LEITURAX" Then
                    On Error Resume Next
                    Inicial = Mid(Wz, 12, 6)
                    If CaminhoCliente = "SAVEG" Then
                        Final = Mid(Wz, 19, 6)
                    Else
                        Final = Mid(Wz, 19, 6) + 1
                    End If
                End If
2500
                On Error GoTo 0
                If Left$(Wz, 2) = "F " And Replace(Mid(Wz, 3, 10), "-", "/") = Format(TxtDataBase, "MM/DD/YYYY") Then OkData = True
                If Left(Wz, 6) = "1 DATA" And Replace(Mid(Wz, 10, 10), "-", "/") = Format(TblWorkEmp("Data"), "MM/DD/YYYY") Then OkData = True
                If Left(Wz, 6) = "1 DATA" And Replace(Mid(Wz, 10, 10), "-", "/") <> Format(TblWorkEmp("Data"), "MM/DD/YYYY") Then OkData = False
                If OkData = True Then
                    If Left(Wz, 7) = "1 CUPOM" Then
                        '****************************************************************************************************************
                        BaseRateio = 0
                        ValorRateio = DescontoCupom
                        '****************************************************************************************************************
                        For AA = 1 To Pos
                            If Vlr(AA) > 0 Then
                                BaseRateio = BaseRateio + Vlr(AA)
                                MaxItemRateio = AA
                            End If
                        Next AA
                        '****************************************************************************************************************
                        For AA = 1 To Pos
                            If Vlr(AA) > 0 Then
                                If MaxItemRateio <> AA Then
                                   RateioDesc = Round(DescontoCupom / BaseRateio * Vlr(AA), 2)
                                   If ValorRateio - RateioDesc < 0 Then
                                       RateioDesc = ValorRateio - RateioDesc
                                   End If
                                Else
                                   RateioDesc = ValorRateio
                                End If
                                ValorRateio = Round(ValorRateio - RateioDesc, 2)
                                QtdOk(AA) = QtdOk(AA) + Qtd(AA)
                                Qtd(AA) = 0
                                VlrOk(AA) = VlrOk(AA) + Vlr(AA) - RateioDesc
                                Vlr(AA) = 0
                            End If
                        Next AA
                        '****************************************************************************************************************
                        DescontoCupom = 0
                        ValorRateio = 0
                        '****************************************************************************************************************
                    End If
                    If Left(Wz, 1) = "6" Then
                        For AA = 0 To Pos
                            Cancelado = Cancelado + Abs(Vlr(AA))
                            Qtd(AA) = 0
                            Vlr(AA) = 0
                        Next AA
                        TotalizadorDescontosRat(NumEcf) = TotalizadorDescontosRat(NumEcf) - UltimoVlrDesconto
                        DescontoCupom = 0
                    End If
                    If Left(Wz, 1) = "2" Or Left(Wz, 1) = "5" Then
                        If Left(Wz, 1) = "2" And Mid(Wz, 3, 8) = "00000002" And Mid(Wz, 15, 1) = "0" Then
                           WzAnterior = Wz
                        End If
                        If Mid(Wz, 44, 2) <> "00" Then
                            CodRedutor = Mid(Wz, 17, 5) + "-" + Mid(Wz, 22, 1) + "/" + Mid(Wz, 44, 2)
                        Else
                            If CaminhoCliente = "SAVEG" Then
                                CodRedutor = "03598-0/12"
                            Else
                                CodRedutor = "00001-9" + "/01"
                            End If
                        End If
                        For AA = 1 To PosMax
                            If Codigos(AA) = CodRedutor Then
                                GoTo 2600
                                Exit For
                            End If
                        Next AA
                        PosMax = AA
                        Codigos(AA) = CodRedutor
2600
                        If Pos < PosMax Then Pos = PosMax
                        If Left(Wz, 1) = "2" Then Multiplique = 1 Else Multiplique = -1
                        Quantidade = Val(Mid(Wz, 23, 6)) * Multiplique
                        Qtd(AA) = Qtd(AA) + Quantidade
                        Valor = Val(Mid(Wz, 48, 9)) * Multiplique
                        If Left(Wz, 1) = "5" Then Cancelado = Cancelado + Abs(Valor)
                        Vlr(AA) = Vlr(AA) + Valor
                        '********************************************************************************************************
                        '********************************************************************************************************
                        '************************* PRODUTOS COMPLEMENTAR ********************************************************
                        '********************************************************************************************************
                        For LoopCompl = 1 To ProdComplItem
                            If Mid(ProdCompl(LoopCompl), 1, 7) = Left(CodRedutor, 7) Then
                                ProdComplQtd(LoopCompl) = ProdComplQtd(LoopCompl) + MVal(Right(ProdCompl(LoopCompl), 12))
                                ProdComplOk = True
                                Exit For
                            End If
                        Next LoopCompl
                        '********************************************************************************************************
                    End If
                End If
3000
            Wend
            Termometro2.Value = Termometro2.Max
            Close #1
            '********************************************************************************************************************
            BaseRateio = 0
            ValorRateio = DescontoCupom
            '****************************************************************************************************************
            For AA = 1 To Pos
                If Vlr(AA) > 0 Then
                    BaseRateio = BaseRateio + Vlr(AA)
                    MaxItemRateio = AA
                End If
            Next AA
            '****************************************************************************************************************
            For AA = 1 To Pos
                If Vlr(AA) > 0 Then
                    If MaxItemRateio <> AA Then
                       RateioDesc = Round(DescontoCupom / BaseRateio * Vlr(AA), 2)
                       If ValorRateio - RateioDesc < 0 Then
                           RateioDesc = ValorRateio - RateioDesc
                       End If
                    Else
                       RateioDesc = ValorRateio
                    End If
                    ValorRateio = Round(ValorRateio - RateioDesc, 2)
                    QtdOk(AA) = QtdOk(AA) + Qtd(AA)
                    Qtd(AA) = 0
                    VlrOk(AA) = VlrOk(AA) + Vlr(AA) - RateioDesc
                    Vlr(AA) = 0
                End If
            Next AA
            '****************************************************************************************************************
            DescontoCupom = 0
            ValorRateio = 0
            '****************************************************************************************************************
            Termometro2.Value = 0
            Termometro2.Max = Pos
            '********************************************************************************************************************
            LblMsn.Caption = "IMPORTAÇÃO DE CHECKOUTS" + vbCrLf + "ECF : " + MFormat(NumEcf, "##") + "    ITENS : " + MFormat(Pos, "99999")
            DoEvents
            '********************************************************************************************************************
            For AA = 1 To Pos
                Termometro2.Value = AA
                If VlrOk(AA) > 0 Then
                    SqlLdrBuf = 3
                    For SqlLdrCol = 1 To SqlLdrNome(0, 3)
                        If SqlLdrNome(SqlLdrCol, 3) = UCase("EMPRESA") Then SqlLdrCpo = TblWorkEmp("Empresa"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 4000
                        If SqlLdrNome(SqlLdrCol, 3) = UCase("CODIGO") Then SqlLdrCpo = Left(Codigos(AA), 7): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 4000
                        If SqlLdrNome(SqlLdrCol, 3) = UCase("ECF") Then SqlLdrCpo = MFormat(NumEcf, "##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 4000
                        If SqlLdrNome(SqlLdrCol, 3) = UCase("DEPTO") Then SqlLdrCpo = Right(Codigos(AA), 2): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 4000
                        If SqlLdrNome(SqlLdrCol, 3) = UCase("QUANTIDADE") Then SqlLdrCpo = MFormat(QtdOk(AA), "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 4000
                        If SqlLdrNome(SqlLdrCol, 3) = UCase("TOTAL") Then SqlLdrCpo = MFormat(VlrOk(AA), "99999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 4000
4000
                    Next SqlLdrCol
                End If
            Next AA
            '********************************************************************************************************************
            SQL = "SELECT * FROM VendaEcfZItem " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro IN (" + Chr(13)
            SQL = SQL + "              SELECT Registro" + Chr(13)
            SQL = SQL + "              FROM  VendaEcfZ" + Chr(13)
            SQL = SQL + "              WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "              AND   Data =  " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
            SQL = SQL + "              )"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Trib = TblCons("Tributacao")
                    If Trib = " 2,16" Then Totalizador02(NumEcf) = TblCons("VrBase")
                    If Trib = " 3,10" Then Totalizador03(NumEcf) = TblCons("VrBase")
                    If Trib = " 7,00" Then Totalizador07(NumEcf) = TblCons("VrBase")
                    If Trib = " 8,40" Then Totalizador08(NumEcf) = TblCons("VrBase")
                    If Trib = "12,00" Then Totalizador12(NumEcf) = TblCons("VrBase")
                    If Trib = "18,00" Then Totalizador18(NumEcf) = TblCons("VrBase")
                    If Trib = "25,00" Then Totalizador25(NumEcf) = TblCons("VrBase")
                    If Trib = "IS" Then TotalizadorIsentas(NumEcf) = TblCons("VrBase")
                    If Trib = "OU" Then TotalizadorOutras(NumEcf) = TblCons("VrBase")
                    If Trib = "NT" Then TotalizadorNaoTributados(NumEcf) = TblCons("VrBase")
                    If Trib = "ST" Then TotalizadorSubstituicao(NumEcf) = TblCons("VrBase")
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "INSERT INTO  " + Usuariooracle + "." + "VendaOutX " + Chr(13)
            SQL = SQL + "(ECF    ," + Chr(13)
            SQL = SQL + " INICIAL     ," + Chr(13)
            SQL = SQL + " FINAL        ," + Chr(13)
            SQL = SQL + " CANCELADO     ," + Chr(13)
            SQL = SQL + " Totalizador02 ," + Chr(13)
            SQL = SQL + " Totalizador03 ," + Chr(13)
            SQL = SQL + " Totalizador07 ," + Chr(13)
            SQL = SQL + " Totalizador08 ," + Chr(13)
            SQL = SQL + " Totalizador12 ," + Chr(13)
            SQL = SQL + " Totalizador18 ," + Chr(13)
            SQL = SQL + " Totalizador25 ," + Chr(13)
            SQL = SQL + " TotalizadorIsentas ," + Chr(13)
            SQL = SQL + " TotalizadorOutras ," + Chr(13)
            SQL = SQL + " TotalizadorSubstituicao ," + Chr(13)
            SQL = SQL + " TotalizadorNaoTributados ," + Chr(13)
            SQL = SQL + " TotalizadorDescontos ," + Chr(13)
            SQL = SQL + " TotalizadorDescontosRat ," + Chr(13)
            SQL = SQL + " TotalizadorCancelamentos ," + Chr(13)
            SQL = SQL + " TotalizadorAcrescimos ," + Chr(13)
            SQL = SQL + " TotalizadorServicos)" + Chr(13)
            SQL = SQL + " VALUES(" + Chr(13)
            SQL = SQL + MSqlStr(MFormat(NumEcf, "##")) + " , " + Chr(13)
            SQL = SQL + MSqlStr(Inicial) + " , " + Chr(13)
            SQL = SQL + MSqlStr(Final) + " , " + Chr(13)
            SQL = SQL + MSqlNum(Cancelado) + " , " + Chr(13)
            SQL = SQL + MSqlNum(Totalizador02(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador03(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador07(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador08(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador12(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador18(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador25(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorIsentas(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorOutras(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorSubstituicao(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorNaoTributados(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorDescontos(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorDescontosRat(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorCancelamentos(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorAcrescimos(NumEcf)) + " ," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorServicos(NumEcf)) + " )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
    Next NumEcf
    Close #1
    Close #2
    Close #3
    '****************************************************************************************************************************
    Me.Caption = "Gerando Arquivo VendaOut"
    LblMsn = "Gerando Arquivo VendaOut": DoEvents
    '****************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '****************************************************************************************************************************
    Me.Caption = "Gerando Indices..."
    LblMsn = "Gerando Indices...": DoEvents
    '****************************************************************************************************************************
    SQL = "CREATE INDEX CODIGO ON " + Usuariooracle + "." + "VendaOut (Codigo,Ecf) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE INDEX ECF ON " + Usuariooracle + "." + "VendaOut (Ecf,Codigo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If ProdComplOk = True Then
        Me.Caption = "Gerando Gems de Saidas Diversas"
        LblMsn = "Gerando Gems de Saidas Diversas": DoEvents
        '************************************************************************************************************************
        '***************************************** CADASTRO *********************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        RegGems = TblWorkEmp("Empresa") + Right(MFormat(MVal(TblEstGems(0)) + 1, "########"), 6)
        Set TblEstGems = Nothing
5000
        '********************************************************************************************************************
        SQL = "SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(RegGems)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            RegGems = TblWorkEmp("Empresa") + Right(MFormat(MVal(RegGems) + 1, "########"), 6)
            Set TblCons = Nothing
            GoTo 5000
        End If
        Set TblCons = Nothing
        '********************************************************************************************************************
        SQL = " INSERT INTO EstGems (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " TipoGems," + Chr(13)
        SQL = SQL + " EmpresaEntrada," + Chr(13)
        SQL = SQL + " EmpresaSaida," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " Prazo," + Chr(13)
        SQL = SQL + " DocumentoEmitente," + Chr(13)
        SQL = SQL + " Documento," + Chr(13)
        SQL = SQL + " DocumentoEspecie," + Chr(13)
        SQL = SQL + " DocumentoSerie," + Chr(13)
        SQL = SQL + " DocumentoData," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " CFOP," + Chr(13)
        SQL = SQL + " Ipi," + Chr(13)
        SQL = SQL + " Icms," + Chr(13)
        SQL = SQL + " IcmsSt," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIpi," + Chr(13)
        SQL = SQL + " BaseIcms," + Chr(13)
        SQL = SQL + " ValorContabil," + Chr(13)
        SQL = SQL + " ValorTotal," + Chr(13)
        SQL = SQL + " Aplicacao," + Chr(13)
        SQL = SQL + " DescontoItem," + Chr(13)
        SQL = SQL + " FreteItem," + Chr(13)
        SQL = SQL + " FreteAliquota," + Chr(13)
        SQL = SQL + " DespAces," + Chr(13)
        SQL = SQL + " DespAcesItem," + Chr(13)
        SQL = SQL + " DespAcesAliquota," + Chr(13)
        SQL = SQL + " Observacao," + Chr(13)
        SQL = SQL + " PagarCalcular," + Chr(13)
        SQL = SQL + " FiscaisCalcular," + Chr(13)
        SQL = SQL + " ContabilCalcular," + Chr(13)
        SQL = SQL + " ConferidoOk," + Chr(13)
        SQL = SQL + " EtiquetaOk," + Chr(13)
        SQL = SQL + " UsuarioCadastro)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(RegGems) + "," + Chr(13)                                                                     'REGISTRO
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                       'EMPRESA
        SQL = SQL + MSqlStr("4") + "," + Chr(13)                                                                         'TIPOGEMS
        SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                          'EMPRESAENTRADA
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                       'EMPRESA SAIDA
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                          'DATA
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'PRAZO
        SQL = SQL + MSqlStr(Vinculo_EmpresaTabela(TblWorkEmp("Empresa"), "CadFornecedor")) + "," + Chr(13)               'DOCUMENTOEMITENTE
        SQL = SQL + AspTip + Format(TblWorkEmp("Data"), "DDMMYY") + AspTip + "," + Chr(13)                               'DOCUMENTO
        SQL = SQL + AspTip + "MR" + AspTip + "," + Chr(13)                                                               'DOCUMENTOESPECIE
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'DOCUMENTOSERIE
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)                                                                           'DOCUMENTODATA
        SQL = SQL + MSqlStr("509") + "," + Chr(13)                                                                       'TipoMovimento
        SQL = SQL + MSqlStr("0000") + "," + Chr(13)                                                                      'CFOP
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'IPI
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'ICMS
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'ICMSST
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'SegFrete
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'Desconto
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'BASEIPI
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'BASEICMS
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'VALORCONTABIL
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'VALORTOTAL
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'APLICACAO
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'DescontoITEM
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'FRETEITEM
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'FRETEALIQUOTA
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'DESPACES
        SQL = SQL + "NULL ," + Chr(13)                                                                                   'DESPACESITEM
        SQL = SQL + MSqlStr("0") + "," + Chr(13)                                                                         'DESPACESALIQUOTA
        SQL = SQL + MSqlStr("GERADO BASE FECHAMENTO DE VENDAS DO VENDAECF") + "," + Chr(13)                              'OBSERVACAO
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'PAGARCALCULAR
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'FISCAISCALCULAR
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'CONTABILCALCULAR
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'CONFERIDOOK
        SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                         'ETIQUETAOK
        SQL = SQL + MSqlStr(Usuariooracle) + ")"                                                                         'USUARIOCADASTRO
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        '************************************* ITEM *************************************************************************
        '********************************************************************************************************************
        TotalGems = 0
        For LoopCompl = 0 To ProdComplItem
            If ProdComplQtd(LoopCompl) > 0 Then
                ProdutoCompl = Mid(ProdCompl(LoopCompl), 8, 7)
                ProdutoQuant = ProdComplQtd(LoopCompl)
                '************************************************************************************************************
                ProdutoCusto = VerificarCusto("CustoTransferencia", ProdutoCompl, TblWorkEmp("Empresa"), TblWorkEmp("Data"))
                TotalGems = TotalGems + ProdutoQuant * ProdutoCusto
                '************************************************************************************************************
                SQL = " INSERT INTO EstGemsItem (" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " Produto," + Chr(13)
                SQL = SQL + " Quantidade," + Chr(13)
                SQL = SQL + " Unitario," + Chr(13)
                SQL = SQL + " Ipi," + Chr(13)
                SQL = SQL + " Icms," + Chr(13)
                SQL = SQL + " SegFrete," + Chr(13)
                SQL = SQL + " Desconto," + Chr(13)
                SQL = SQL + " BaseIpi," + Chr(13)
                SQL = SQL + " BaseIcms," + Chr(13)
                SQL = SQL + " Reducao," + Chr(13)
                SQL = SQL + " Custo," + Chr(13)
                SQL = SQL + " Etiqueta," + Chr(13)
                SQL = SQL + " Estoque," + Chr(13)
                SQL = SQL + " DespAces," + Chr(13)
                SQL = SQL + " Embalagem," + Chr(13)
                SQL = SQL + " Sequencia," + Chr(13)
                SQL = SQL + " Total," + Chr(13)
                SQL = SQL + " DescontoRat," + Chr(13)
                SQL = SQL + " DescontoPer," + Chr(13)
                SQL = SQL + " PISBase," + Chr(13)
                SQL = SQL + " Pis," + Chr(13)
                SQL = SQL + " CofinsBase," + Chr(13)
                SQL = SQL + " Cofins," + Chr(13)
                SQL = SQL + " Decreto)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(RegGems) + "," + Chr(13)                                                             'REGISTRO
                SQL = SQL + MSqlStr(ProdutoCompl) + "," + Chr(13)                                                        'PRODUTO
                SQL = SQL + MSqlNum(ProdutoQuant) + "," + Chr(13)                                                        'QUANTIDADE
                SQL = SQL + MSqlNum(ProdutoCusto) + "," + Chr(13)                                                        'UNITARIO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'IPI
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'ICMS
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'SegFrete
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'Desconto
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'BASEIPI
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'BASEICMS
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'REDUCAO
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'CUSTO
                SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                  'ETIQUETA
                SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                  'ESTOQUE
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'DESPACES
                SQL = SQL + MSqlNum(1) + "," + Chr(13)                                                                   'EMBALAGEM
                SQL = SQL + MSqlStr("000000") + "," + Chr(13)                                                            'SEQUENCIA
                SQL = SQL + MSqlNum(ProdutoQuant * ProdutoCusto) + "," + Chr(13)                                         'TOTAL
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'DescontoRAT                                                            ' DescontoRAT," + Chr(13)
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'DescontoPER
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'PISBASE
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'PIS
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'COFINSBASE
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   'COFINS
                SQL = SQL + MSqlStr("0000") + ")"                                                                        'DECRETO
                AbreTabela.SqlSELECT (SQL)
            End If
        Next LoopCompl
        '********************************************************************************************************************
        SQL = " INSERT INTO EstGemsAplicacao (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " CCusto," + Chr(13)
        SQL = SQL + " TipoMovimento," + Chr(13)
        SQL = SQL + " Percentual," + Chr(13)
        SQL = SQL + " Fator," + Chr(13)
        SQL = SQL + " Valor)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(RegGems) + "," + Chr(13)                                                                      'REGISTRO
        SQL = SQL + MSqlStr("00000") + "," + Chr(13)                                                                      'CCUSTO
        SQL = SQL + MSqlStr("509") + "," + Chr(13)                                                                        'TipoMovimento
        SQL = SQL + MSqlNum(100) + "," + Chr(13)                                                                          'PERCENTUAL
        SQL = SQL + MSqlNum(100) + "," + Chr(13)                                                                          'FATOR
        SQL = SQL + MSqlNum(TotalGems) + ")"                                                                              'VALOR
        AbreTabela.SqlSELECT (SQL)
    End If
    '************************************************************************************************************************
    Me.Caption = Titulo
End Sub
Private Sub Distribuicao()
    Dim Quantidade As Double
    Dim Unitario As Double
    Dim ValorTotal As Double
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) FROM VendaEcf,VendaEcfDist" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcf.Registro = VendaEcfDist.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Data = " + MSqlDat(TblWorkEmp("Data"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        Me.Hide
        MsgBox "A distribuição desta data já foi executada !!!" + Chr(13) + Chr(13) + "Impossivel faze-la novamente ...", vbExclamation, "Atenção  ! ! !"
        Me.Show
        DoEvents
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    '****************************************************************************************************************************
    DatBase = Format(CDate(TblWorkEmp("Data")), "DDMMYY")
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Confirme a Distribuição de Produtos" + Chr(13) + Chr(13) + "  Empresa : " + TblWorkEmp("Empresa") + "   -    " + CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")), vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then
        Me.Hide
        DoEvents
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando Ecfs a Distribuir ..."
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + "." + "VendaEcfDist_Tmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + "." + "VendaEcfDist_Tmp"
    SQL = SQL + "(Produto      VARCHAR(7),"
    SQL = SQL + " Quantidade   NUMBER(12,3),"
    SQL = SQL + " Total        NUMBER(16,4),"
    SQL = SQL + " QuantidadeOk NUMBER(13,3))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + Usuariooracle + "." + "VendaEcfDist_Tmp " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " SUM(Quantidade)," + Chr(13)
    SQL = SQL + " SUM(Total)," + Chr(13)
    SQL = SQL + " 0 " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcfProd " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcf " + Chr(13)
    SQL = SQL + "              WHERE " + Chr(13)
    SQL = SQL + "              Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "              AND " + Chr(13)
    SQL = SQL + "              Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + "              AND " + Chr(13)
    SQL = SQL + "              GerencialOk = " + MSqlStr("X") + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " GROUP BY Produto"
    SQL = SQL + " ORDER BY Produto"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Me.Caption = "Distribuindo Produtos ..."
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ROWID, " + Chr(13)
    SQL = SQL + " Produto, " + Chr(13)
    SQL = SQL + " Quantidade, " + Chr(13)
    SQL = SQL + " Total " + Chr(13)
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaEcfDist_Tmp" + Chr(13)
    SQL = SQL + " ORDER BY Produto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Produto = TblCons("Produto")
            Quantidade = MVal(TblCons("Quantidade"))
            If Quantidade > 0 Then
                Unitario = MVal(TblCons("Total")) / MVal(TblCons("Quantidade"))
                ValorTotal = MVal(TblCons("Total"))
                '****************************************************************************************************************
                Me.Caption = "Distribuindo Produtos ...  : " + Produto
                DoEvents
                '****************************************************************************************************************
                SQL = "SELECT COUNT(*) AS Items, SUM(Quantidade) AS QtdTotal FROM VendaEcfProd" + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcf " + Chr(13)
                SQL = SQL + "              WHERE " + Chr(13)
                SQL = SQL + "              Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "              AND " + Chr(13)
                SQL = SQL + "              Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
                SQL = SQL + "              AND " + Chr(13)
                SQL = SQL + "              GerencialOk IS NULL" + Chr(13)
                SQL = SQL + "              )" + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Produto = " + MSqlStr(Produto)
                Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                Items = TblConsTot("Items")
                QtdTotal = TblConsTot("QtdTotal")
                Set TblConsTot = Nothing
                '****************************************************************************************************************
                If Quantidade > 0 Then
                    '************************************************************************************************************
                    SQL = "SELECT Registro, SUM(Quantidade) AS QtdInd FROM VendaEcfProd" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Registro IN (SELECT Registro FROM VendaEcf " + Chr(13)
                    SQL = SQL + "              WHERE " + Chr(13)
                    SQL = SQL + "              Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + "              AND " + Chr(13)
                    SQL = SQL + "              Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
                    SQL = SQL + "              AND " + Chr(13)
                    SQL = SQL + "              GerencialOk IS NULL" + Chr(13)
                    SQL = SQL + "              )" + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Produto = " + MSqlStr(Produto) + Chr(13)
                    SQL = SQL + " GROUP BY Registro"
                    SQL = SQL + " ORDER BY Registro"
                    Set TblConsTot = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsTot.EOF Or Quantidade = 0) Then
                        TblConsTot.MoveFirst
                        While Not (TblConsTot.EOF Or Quantidade = 0)
                            '****************************************************************************************************
                            Registro = TblConsTot("Registro")
                            QtdInd = TblConsTot("QtdInd")
                            '****************************************************************************************************
                            If Items = 1 Then
                                QtdDistr = Quantidade
                                VlrDistr = ValorTotal
                            Else
                                QtdDistr = Int(QtdInd / QtdTotal * Quantidade + 0.9)
                                VlrDistr = QtdDistr * Unitario
                            End If
                            '****************************************************************************************************
                            Quantidade = Quantidade - QtdDistr
                            ValorTotal = ValorTotal - VlrDistr
                            '****************************************************************************************************
                            If Quantidade < 0 Then
                                QtdDistr = QtdDistr + Quantidade
                                VlrDistr = VlrDistr + ValorTotal
                                Quantidade = 0
                                ValorTotal = 0
                            End If
                            Items = Items - 1
                            '****************************************************************************************************
                            If QtdDistr > 0 Then
                                SQL = "INSERT INTO VendaEcfDist (" + Chr(13)
                                SQL = SQL + " Registro," + Chr(13)
                                SQL = SQL + " Produto," + Chr(13)
                                SQL = SQL + " Quantidade," + Chr(13)
                                SQL = SQL + " Unitario," + Chr(13)
                                SQL = SQL + " Total)" + Chr(13)
                                SQL = SQL + " VALUES(" + Chr(13)
                                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + MSqlStr(Produto) + "," + Chr(13)
                                SQL = SQL + MSqlNum(QtdDistr) + "," + Chr(13)
                                SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)
                                SQL = SQL + MSqlNum(VlrDistr) + ")" + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '************************************************************************************************
                                SQL = "UPDATE " + Usuariooracle + "." + "VendaEcfDist_Tmp SET " + Chr(13)
                                SQL = SQL + " QuantidadeOk = QuantidadeOk + " + MSqlNum(QtdDistr) + Chr(13)
                                SQL = SQL + " WHERE " + Chr(13)
                                SQL = SQL + " ROWID = " + MSqlStr(TblCons("ROWID"))
                                AbreTabela.SqlSELECT (SQL)
                            End If
                            '****************************************************************************************************
                            TblConsTot.MoveNext
                        Wend
                    End If
                End If
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Limpando Arquivamento dos Produtos Não Distribuidos ..."
    '****************************************************************************************************************************
    SQL = "DELETE " + Chr(13)
    SQL = SQL + " VendaDistribuicao " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data = " + MSqlDat(TblWorkEmp("Data"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Arquivando Produtos Não Distribuidos ..."
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaDistribuicao (Empresa,Data,Produto,Quantidade)" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ","
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ","
    SQL = SQL + " Produto, " + Chr(13)
    SQL = SQL + " NVL(V.Quantidade,0) - NVL(V.QuantidadeOk,0)" + Chr(13)
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaEcfDist_Tmp V" + Chr(13)
    SQL = SQL + " WHERE NVL(V.Quantidade,0) - NVL(V.QuantidadeOk,0) > 0"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Analisando Produtos Não Distribuidos ..."
    '****************************************************************************************************************************
    ListaDistrNegativa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " V.Produto, " + Chr(13)
    SQL = SQL + " P.Nome, " + Chr(13)
    SQL = SQL + " V.Quantidade, " + Chr(13)
    SQL = SQL + " V.QuantidadeOk " + Chr(13)
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaEcfDist_Tmp V,CadProduto P" + Chr(13)
    SQL = SQL + " WHERE  V.Produto = P.Codigo" + Chr(13)
    SQL = SQL + " AND  NVL(V.Quantidade,0) <> NVL(V.QuantidadeOk,0)" + Chr(13)
    SQL = SQL + " ORDER BY P.Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Produto") + " "
            Ms = Ms + Left(TblCons("Nome") + Space(40), 40) + "    "
            Ms = Ms + MFormat(TblCons("Quantidade"), "9999999#,#") + "    "
            Ms = Ms + MFormat(TblCons("QuantidadeOk"), "9999999#,#") + "    "
            Ms = Ms + MFormat(TblCons("Quantidade") - MVal(TblCons("QuantidadeOk")), "9999999#,#")
            ListaDistrNegativa.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
End Sub
Private Sub CmdDistrOk_Click()
    DoEvents
    Limpa_Campos
    Ativa_Botao
    Me.Show
    Exit Sub
End Sub
Private Sub AnalisarValor()
    Me.Hide
    Msg = MsgBox("Confirme a Analise de Valores  ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then
        DoEvents
        Limpa_Campos
        Ativa_Botao
        Me.Show
        Exit Sub
    End If
    TxtAnaliseMin = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    TxtAnaliseMax = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    Me.Show
    DoEvents
    FraAnalise.Visible = True
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <='50' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
            ListaEmpresa.ListIndex = A
            Exit For
        End If
    Next A
    Screen.MousePointer = 0
    TxtAnaliseMin.SetFocus
End Sub
Private Sub CmdAnaliseCancel_Click()
    Limpa_Campos
    Ativa_Botao
    Exit Sub
End Sub
Private Sub CmdAnaliseOk_Click()
    Screen.MousePointer = vbHourglass
    ListaAnalise.Clear
    ListaAnaliseGems.Clear
    ListaAnaliseProduto.Clear
    ListaAnaliseEcf.Clear
    CmdAnaliseAjustar.Enabled = False
    '****************************************************************************************************************************
    Dim EcfLista(9999) As String
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = "Analisando VendaEcf ..."
    '****************************************************************************************************************************
    SQL = "SELECT "
    SQL = SQL + " VendaEcf.Ecf AS Ecf," + Chr(13)
    SQL = SQL + " VendaEcf.Data AS Data," + Chr(13)
    SQL = SQL + " SUM(VendaEcf.ValorContabil) AS Total" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcf.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Data  BETWEEN  " + MSqlDat(TxtAnaliseMin) + " AND " + MSqlDat(TxtAnaliseMax) + Chr(13)
    SQL = SQL + " GROUP BY VendaEcf.Ecf,VendaEcf.Data"
    SQL = SQL + " ORDER BY VendaEcf.Ecf,VendaEcf.Data"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Linha = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Linha = Linha + 1
            EcfLista(Linha) = MFormat(TblCons("Ecf"), "##") + " " + MFormat(TblCons("Data"), "##/##/####") + MFormat(TblCons("Total"), "9999999.99#,##") + MFormat(0, "9999999.99#,##") + MFormat(0, "9999999.99#,##")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Analisando VendaEcf Itens Fiscais ..."
    '****************************************************************************************************************************
    SQL = "SELECT "
    SQL = SQL + " VendaEcf.Ecf AS Ecf," + Chr(13)
    SQL = SQL + " VendaEcf.Data AS Data," + Chr(13)
    SQL = SQL + " SUM(VendaEcfItem.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf," + Chr(13)
    SQL = SQL + " VendaEcfItem" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcf.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Registro=VendaEcfItem.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Data  BETWEEN  " + MSqlDat(TxtAnaliseMin) + " AND " + MSqlDat(TxtAnaliseMax)
    SQL = SQL + " GROUP BY VendaEcf.Ecf,VendaEcf.Data"
    SQL = SQL + " ORDER BY VendaEcf.Ecf,VendaEcf.Data"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Me.Caption = "Analisando VendaEcf Itens Fiscais ...   ECF : " + MFormat(TblCons("Ecf"), "##") + "       DATA :" + MFormat(TblCons("Data"), "##/##/####")
            '********************************************************************************************************************
            Ok = False
            For A = 1 To Linha
                If Left(EcfLista(A), 13) = MFormat(TblCons("Ecf"), "##") + " " + MFormat(TblCons("Data"), "##/##/####") Then
                    EcfLista(A) = Left(EcfLista(A), 27) + MFormat(TblCons("Total"), "9999999.99#,##")
                    Ok = True
                    Exit For
                End If
            Next A
            If Ok = False Then
                Linha = Linha + 1
                EcfLista(Linha) = MFormat(TblCons("Ecf"), "##") + " " + MFormat(TblCons("Data"), "##/##/####") + MFormat(0, "9999999.99#,##") + MFormat(TblCons("Total"), "9999999.99#,##") + MFormat(0, "9999999.99#,##")
            End If
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Me.Caption = "Analisando VendaEcf Produtos ..."
    '****************************************************************************************************************************
    Dim GerencialOk(99) As Boolean
    SQL = "SELECT "
    SQL = SQL + " VendaEcf.Ecf AS Ecf," + Chr(13)
    SQL = SQL + " VendaEcf.GerencialOk AS GerencialOk," + Chr(13)
    SQL = SQL + " VendaEcf.Data AS Data," + Chr(13)
    SQL = SQL + " SUM(VendaEcfProd.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf," + Chr(13)
    SQL = SQL + " VendaEcfProd" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcf.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Registro=VendaEcfProd.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Data  BETWEEN  " + MSqlDat(TxtAnaliseMin) + " AND " + MSqlDat(TxtAnaliseMax)
    SQL = SQL + " GROUP BY VendaEcf.Ecf,VendaEcf.GerencialOk,VendaEcf.Data"
    SQL = SQL + " ORDER BY VendaEcf.Ecf,VendaEcf.GerencialOk,VendaEcf.Data"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Me.Caption = "Analisando VendaEcf Produtos ...   ECF : " + MFormat(TblCons("Ecf"), "##") + "       DATA :" + MFormat(TblCons("Data"), "##/##/####")
            '********************************************************************************************************************
            GerencialOk(TblCons("Ecf")) = False: If TblCons("GerencialOk") = "X" Then GerencialOk(TblCons("Ecf")) = True
            Ok = False
            For A = 1 To Linha
                If Left(EcfLista(A), 13) = MFormat(TblCons("Ecf"), "##") + " " + MFormat(TblCons("Data"), "##/##/####") Then
                    EcfLista(A) = Left(EcfLista(A), 41) + MFormat(TblCons("Total"), "9999999.99#,##")
                    Ok = True
                    Exit For
                End If
            Next A
            If Ok = False Then
                Linha = Linha + 1
                EcfLista(Linha) = MFormat(TblCons("Ecf"), "##") + " " + MFormat(TblCons("Data"), "##/##/####") + MFormat(0, "9999999.99#,##") + MFormat(0, "9999999.99#,##") + MFormat(TblCons("Total"), "9999999.99#,##")
            End If
            TblCons.MoveNext
        Wend
    End If
    ListaAnalise.Clear
    '****************************************************************************************************************************
    'AGRUPAR CAIXAS 01 + 51
    '****************************************************************************************************************************
    Dim LinhaTmp(50) As String
    For A = 1 To Linha
        NumEcf = Mid(EcfLista(A), 1, 2)
        If NumEcf <= "50" Then
            LinhaTmp(NumEcf) = EcfLista(A)
        End If
    Next A
    For A = 1 To Linha
        NumEcf = Mid(EcfLista(A), 1, 2)
        If NumEcf > "50" Then
            VlrEcf = MVal(Replace(Mid(EcfLista(A), 16, 12), ".", ""))
            VlrFis = MVal(Replace(Mid(EcfLista(A), 30, 12), ".", ""))
            VlrPro = MVal(Replace(Mid(EcfLista(A), 45, 12), ".", ""))
            VlrEcfAc = MVal(Replace(Mid(LinhaTmp(NumEcf - 50), 16, 12), ".", "")) + VlrEcf
            VlrFisAc = MVal(Replace(Mid(LinhaTmp(NumEcf - 50), 30, 12), ".", "")) + VlrFis
            VlrProAc = MVal(Replace(Mid(LinhaTmp(NumEcf - 50), 45, 12), ".", "")) + VlrPro
            '************************************* LINHATMP(NUMECF50) = MFORMAT(NUMECF50, "") + MID(ECFLISTA(A), 3, 14) + MFORMAT
            LinhaTmp(NumEcf - 50) = MFormat(NumEcf - 50, "##") + Mid(EcfLista(A), 3, 14) + MFormat(VlrProAc, "9999.99#,##") + "   " + MFormat(VlrProAc, "9999.99#,##") + "   " + MFormat(VlrProAc, "9999.99#,##")
        Else
            LinhaTmp(NumEcf) = EcfLista(A)
        End If
    Next A
    For A = 1 To 99: EcfLista(A) = "": Next A
        Linha = 0
        For A = 1 To 50
            If Val(Mid(LinhaTmp(A), 1, 2)) > 0 Then
                Linha = Linha + 1
                EcfLista(Linha) = LinhaTmp(A)
            End If
        Next A
        '************************************************************************************************************************
        For A = 1 To Linha
            NumEcf = Mid(EcfLista(A), 1, 2)
            If NumEcf > "50" Or GerencialOk(NumEcf) = True Then
                EcfLista(A) = Left(EcfLista(A), 13) + Mid(EcfLista(A), 42, 14) + Mid(EcfLista(A), 42, 14) + Mid(EcfLista(A), 42, 14)
            End If
            VlrEcf = Mid(EcfLista(A), 14, 14)
            VlrEcfItem = Mid(EcfLista(A), 28, 14)
            VlrEcfProd = Mid(EcfLista(A), 42, 14)
            If VlrEcf = VlrEcfItem And VlrEcf = VlrEcfProd And VlrEcfItem = VlrEcfProd Then
                If OptAnalise(0).Value = True Then ListaAnalise.AddItem (EcfLista(A))
            Else
                ListaAnalise.AddItem (EcfLista(A) + " DIFERENÇA")
            End If
        Next A
        '************************************************************************************************************************
        If ChkAnalise.Value = 1 Then
            Dim EcfListaGems(999) As String
            '********************************************************************************************************************
            Me.Caption = "Analisando VendaEcf Produtos ..."
            '********************************************************************************************************************
            SQL = "SELECT "
            SQL = SQL + " VendaEcf.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(VendaEcfProd.Quantidade) AS Quantidade," + Chr(13)
            SQL = SQL + " SUM(VendaEcfProd.Total) AS Total" + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " VendaEcf," + Chr(13)
            SQL = SQL + " VendaEcfProd" + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " VendaEcf.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.Registro=VendaEcfProd.Registro" + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " VendaEcf.Data  BETWEEN  " + MSqlDat(TxtAnaliseMin) + " AND " + MSqlDat(TxtAnaliseMax)
            SQL = SQL + " GROUP BY VendaEcf.Data"
            SQL = SQL + " ORDER BY VendaEcf.Data"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Linha = 0
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '************************************************************************************************************
                    Me.Caption = "Analisando VendaEcf Produtos ...          DATA :" + MFormat(TblCons("Data"), "##/##/####")
                    '************************************************************************************************************
                    Linha = Linha + 1
                    EcfListaGems(Linha) = MFormat(TblCons("Data"), "##/##/####") + MFormat(TblCons("Quantidade"), "9999999.99#,#") + MFormat(TblCons("Total"), "9999999.99#,##") + MFormat(0, "9999999.99#,#") + MFormat(0, "9999999.99#,##")
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            Me.Caption = "Analisando EstGems Produtos ..."
            '********************************************************************************************************************
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " EstGems.Data AS Data," + Chr(13)
            SQL = SQL + " SUM(EstGemsItem.Quantidade) AS Quantidade," + Chr(13)
            SQL = SQL + " SUM(EstGemsItem.Total) AS Total" + Chr(13)
            SQL = SQL + " FROM  EstGems," + Chr(13)
            SQL = SQL + " EstGemsItem" + Chr(13)
            SQL = SQL + " WHERE EstGems.Empresa = " + MSqlStr(Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)) + Chr(13)
            SQL = SQL + " AND   EstGems.Registro = EstGemsItem.Registro" + Chr(13)
            SQL = SQL + " AND   EstGems.DocumentoEspecie = " + AspTip + UCase("MR") + AspTip + Chr(13)
            SQL = SQL + " AND   EstGems.Data  BETWEEN  " + MSqlDat(TxtAnaliseMin) + " AND " + MSqlDat(TxtAnaliseMax) + Chr(13)
            SQL = SQL + " AND   EstGems.TipoGems = " + AspTip + "7" + AspTip + Chr(13)
            SQL = SQL + " GROUP BY EstGems.Data"
            SQL = SQL + " ORDER BY EstGems.Data"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    '************************************************************************************************************
                    Me.Caption = "Analisando EstGems Produtos ...          DATA :" + MFormat(TblCons("Data"), "##/##/####")
                    '************************************************************************************************************
                    Ok = False
                    For A = 1 To Linha
                        If Left(EcfListaGems(A), 10) = MFormat(TblCons("Data"), "##/##/####") Then
                            EcfListaGems(A) = Left(EcfListaGems(A), 37) + MFormat(TblCons("Quantidade"), "9999999.99#,#") + MFormat(TblCons("Total"), "9999999.99#,##")
                            Ok = True
                            Exit For
                        End If
                    Next A
                    If Ok = False Then
                        Linha = Linha + 1
                        EcfListaGems(Linha) = " " + MFormat(TblCons("Data"), "##/##/####") + MFormat(0, "9999999.99#,#") + MFormat(0, "9999999.99#,##") + MFormat(TblCons("Quantidade"), "9999999.99#,#") + MFormat(TblCons("Total"), "9999999.99#,##")
                    End If
                    TblCons.MoveNext
                Wend
            End If
            '********************************************************************************************************************
            ListaAnaliseGems.Clear
            '********************************************************************************************************************
            For A = 1 To Linha
                QtdEcf = Mid(EcfListaGems(A), 11, 13)
                VlrEcf = Mid(EcfListaGems(A), 24, 14)
                QtdGems = Mid(EcfListaGems(A), 38, 13)
                VlrGems = Mid(EcfListaGems(A), 51, 14)
                Ok = True
                If QtdEcf <> QtdGems Then Ok = False
                If VlrEcf <> VlrGems Then Ok = False
                If Ok = True Then
                    If OptAnalise(0).Value = True Then ListaAnaliseGems.AddItem (EcfListaGems(A))
                Else
                    ListaAnaliseGems.AddItem (EcfListaGems(A) + " DIFER")
                End If
            Next A
        End If
        '************************************************************************************************************************
        Me.Caption = Titulo
        VerificarDifPro
        '************************************************************************************************************************
        If ListaAnaliseGems.ListCount = 0 Then MsgBox "Empresa : " + Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2) + Chr(13) + Chr(13) + "Analisada ...", vbExclamation, "Atenção ! ! !"
        Screen.MousePointer = 0
End Sub
Private Sub TxtAnaliseMin_GotFocus()
    If Opcao = "I" And (TxtAnaliseMin = "" Or MVal(TxtAnaliseMin) = 0) Then
        TxtAnaliseMin = CStr(TblWorkEmp("AnaliseMin"))
    End If
    TxtAnaliseMin.SelStart = 0
    TxtAnaliseMin.SelLength = Len(TxtAnaliseMin)
    TxtAnaliseMin.BackColor = &H80000016
End Sub
Private Sub TxtAnaliseMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAnaliseMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAnaliseMin_LostFocus()
    TxtAnaliseMin.BackColor = &H80000005
    If Len(TxtAnaliseMin) <> 0 Then
        Set Foco = Me.TxtAnaliseMin
        MascTip = "##/##/####": MascCpo = TxtAnaliseMin: Mascara: TxtAnaliseMin = MascRet
        LblNavegacaoDescricao
    End If
End Sub
Private Sub TxtAnaliseMax_GotFocus()
    If Opcao = "I" And (TxtAnaliseMax = "" Or MVal(TxtAnaliseMax) = 0) Then
        TxtAnaliseMax = CStr(TblWorkEmp("AnaliseMax"))
    End If
    TxtAnaliseMax.SelStart = 0
    TxtAnaliseMax.SelLength = Len(TxtAnaliseMax)
    TxtAnaliseMax.BackColor = &H80000016
End Sub
Private Sub TxtAnaliseMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAnaliseMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAnaliseMax_LostFocus()
    TxtAnaliseMax.BackColor = &H80000005
    If Len(TxtAnaliseMax) <> 0 Then
        Set Foco = Me.TxtAnaliseMax
        MascTip = "##/##/####": MascCpo = TxtAnaliseMax: Mascara: TxtAnaliseMax = MascRet
        LblNavegacaoDescricao
    End If
End Sub
Private Sub ListaAnaliseGems_DblClick()
    Screen.MousePointer = vbHourglass
    LstData = Left(ListaAnaliseGems, 10)
    SQL = "SELECT "
    SQL = SQL + " VendaEcfProd.Produto AS Produto," + Chr(13)
    SQL = SQL + " SUM(VendaEcfProd.Quantidade) AS Quantidade," + Chr(13)
    SQL = SQL + " SUM(VendaEcfProd.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf," + Chr(13)
    SQL = SQL + " VendaEcfProd" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcf.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Registro=VendaEcfProd.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Data  =   " + MSqlDat(LstData) + Chr(13)
    SQL = SQL + " GROUP BY VendaEcfProd.Produto" + Chr(13)
    SQL = SQL + " ORDER BY VendaEcfProd.Produto" + Chr(13)
    SQL = SQL + " MINUS " + Chr(13)
    SQL = SQL + " MINUS " + Chr(13)
    SQL = SQL + " SELECT "
    SQL = SQL + " EstGemsItem.Produto AS Produto," + Chr(13)
    SQL = SQL + " SUM(EstGemsItem.Quantidade) AS Quantidade," + Chr(13)
    SQL = SQL + " SUM(EstGemsItem.Total) AS Total" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGems," + Chr(13)
    SQL = SQL + " EstGemsItem" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " EstGems.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " EstGems.Registro=EstGemsItem.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " EstGems.Data  =   " + MSqlDat(LstData) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " EstGems.TipoGems = " + AspTip + "7" + AspTip + Chr(13)
    SQL = SQL + " GROUP BY EstGemsItem.Produto"
    SQL = SQL + " ORDER BY EstGemsItem.Produto"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaAnaliseProduto.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaAnaliseProduto.AddItem (TblCons("Produto") + MFormat(TblCons("Quantidade"), "9999.99#,#") + MFormat(TblCons("Total"), "9999.99#,##"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If ListaAnaliseProduto.ListCount = 0 Then
        CmdAnaliseAjustar.Enabled = False
    Else
        CmdAnaliseAjustar.Enabled = True
    End If
    Screen.MousePointer = 0
End Sub
Private Sub ListaAnaliseProduto_DblClick()
    Screen.MousePointer = vbHourglass
    LstProd = Left(ListaAnaliseProduto, 7)
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " VendaEcf.Registro AS Registro," + Chr(13)
    SQL = SQL + " VendaEcf.Ecf AS Ecf," + Chr(13)
    SQL = SQL + " VendaEcfProd.Quantidade AS Quantidade," + Chr(13)
    SQL = SQL + " VendaEcfProd.Total AS Total" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaEcf," + Chr(13)
    SQL = SQL + " VendaEcfProd" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " VendaEcf.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Registro=VendaEcfProd.Registro" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcf.Data  =   " + MSqlDat(LstData) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " VendaEcfProd.Produto  = " + MSqlStr(LstProd) + Chr(13)
    SQL = SQL + " ORDER BY VendaEcf.Registro " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaAnaliseEcf.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaAnaliseEcf.AddItem (TblCons("Registro") + " " + TblCons("Ecf") + MFormat(TblCons("Quantidade"), "9999.99#,#") + MFormat(TblCons("Total"), "9999.99#,##"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub CmdAnaliseAjustar_Click()
    CmdAnaliseAjustar.Enabled = False
    Screen.MousePointer = vbHourglass
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Data  =   " + MSqlDat(LstData) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " TipoGems = " + AspTip + "7" + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Registro = TblCons("Registro")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "UPDATE EstGems SET " + Chr(13)
    SQL = SQL + " GemsOK = NULL," + Chr(13)
    SQL = SQL + " ConferidoOk = NULL" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro= " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro= " + MSqlStr(Registro) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Produto IN ( "
    For A = 0 To ListaAnaliseProduto.ListCount - 1
        SQL = SQL + MSqlStr(Left(ListaAnaliseProduto.List(A), 7))
        If A <> ListaAnaliseProduto.ListCount - 1 Then
            SQL = SQL + ","
        Else
            SQL = SQL + ")"
        End If
    Next A
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaAnaliseProduto.ListCount - 1
        Lst = Replace(ListaAnaliseProduto.List(A), ".", " ")
        Produto = Mid(Lst, 1, 7)
        Quantidade = Mid(Lst, 8, 10)
        Total = Mid(Lst, 18, 11)
        SQL = " INSERT INTO EstGemsItem(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Embalagem," + Chr(13)
        SQL = SQL + " Quantidade," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " IPI," + Chr(13)
        SQL = SQL + " ICMS," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIPI," + Chr(13)
        SQL = SQL + " BaseICMS," + Chr(13)
        SQL = SQL + " Reducao," + Chr(13)
        SQL = SQL + " Custo," + Chr(13)
        SQL = SQL + " Etiqueta," + Chr(13)
        SQL = SQL + " Estoque)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(Produto) + "," + Chr(13)
        SQL = SQL + AspTip + "1" + AspTip + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Quantidade: Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = Total: Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999#.####": MascCpo = "0": Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Total / Quantidade: Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        SQL = SQL + "NULL" + "," + Chr(13)
        SQL = SQL + "NULL" + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    ListaAnalise.Clear
    ListaAnaliseGems.Clear
    ListaAnaliseProduto.Clear
    ListaAnaliseEcf.Clear
    Screen.MousePointer = 0
    CmdAnaliseOk.SetFocus
End Sub
Private Sub VerificarDifPro()
    Exit Sub
    Screen.MousePointer = vbHourglass
    Emp = TblWorkEmp("Empresa")
    SQL = "SELECT  Registro,Ecf,Data,Sum(ValorContabil) AS  ValorContabil,Sum(ValorProduto) AS  ValorProduto,Sum(ValorContabil)-Sum(ValorProduto) AS  DIFERENCA" + Chr(13)
    SQL = SQL + "FROM" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    SQL = SQL + "    SELECT  Registro,Ecf,Data,ValorContabil,0 AS ValorProduto" + Chr(13)
    SQL = SQL + "    FROM VendaEcf" + Chr(13)
    SQL = SQL + "    WHERE Registro IN" + Chr(13)
    SQL = SQL + "    (" + Chr(13)
    SQL = SQL + "        SELECT Registro FROM" + Chr(13)
    SQL = SQL + "        (" + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(Total) FROM  VendaEcfProd" + Chr(13)
    SQL = SQL + "          WHERE" + Chr(13)
    SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")" + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "              MINUS" + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
    SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "          UNION " + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
    SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "              MINUS" + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(Total) FROM  VendaEcfProd" + Chr(13)
    SQL = SQL + "          WHERE" + Chr(13)
    SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")" + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "     )" + Chr(13)
    SQL = SQL + "    UNION ALL" + Chr(13)
    SQL = SQL + "    SELECT  VendaEcf.Registro,VendaEcf.Ecf,VendaEcf.Data,0 AS ValorContabil,Sum(Total)AS ValorProduto" + Chr(13)
    SQL = SQL + "    FROM VendaEcf,VendaEcfProd" + Chr(13)
    SQL = SQL + "    WHERE" + Chr(13)
    SQL = SQL + "    VendaEcf.Registro=VendaEcfProd.Registro" + Chr(13)
    SQL = SQL + "    AND" + Chr(13)
    SQL = SQL + "    VendaEcf.Registro IN" + Chr(13)
    SQL = SQL + "    (" + Chr(13)
    SQL = SQL + "        SELECT Registro FROM" + Chr(13)
    SQL = SQL + "        (" + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(Total) FROM  VendaEcfProd" + Chr(13)
    SQL = SQL + "          WHERE" + Chr(13)
    SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")" + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "              MINUS" + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
    SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "          UNION " + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
    SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "              MINUS" + Chr(13)
    SQL = SQL + "          SELECT  Registro,Sum(Total) FROM  VendaEcfProd" + Chr(13)
    SQL = SQL + "          WHERE" + Chr(13)
    SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")" + Chr(13)
    SQL = SQL + "          GROUP BY Registro" + Chr(13)
    SQL = SQL + "          ORDER BY Registro" + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "     )" + Chr(13)
    SQL = SQL + "    GROUP BY VendaEcf.Registro,VendaEcf.Ecf,VendaEcf.Data" + Chr(13)
    SQL = SQL + "    ORDER BY VendaEcf.Registro,VendaEcf.Ecf,VendaEcf.Data" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + "GROUP BY Registro,Ecf,Data" + Chr(13)
    SQL = SQL + "ORDER BY Registro,Ecf,Data"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
        Wend
    End If
End Sub

