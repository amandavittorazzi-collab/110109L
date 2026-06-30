VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContAjuste 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ajuste de Saldos de Lançamentos"
   ClientHeight    =   6510
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11505
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmContAjuste.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6525
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   11505
      _Version        =   65536
      _ExtentX        =   20294
      _ExtentY        =   11509
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin Threed.SSFrame FraHelp 
         Height          =   4830
         Left            =   -6500
         TabIndex        =   65
         Top             =   6100
         Visible         =   0   'False
         Width           =   11505
         _Version        =   65536
         _ExtentX        =   20294
         _ExtentY        =   8520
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
         Begin VB.TextBox TxtHelp 
            BackColor       =   &H00D1F7FE&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4455
            Left            =   60
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   66
            Top             =   180
            Width           =   11380
         End
      End
      Begin VB.CommandButton CmdHelp 
         Caption         =   "&Help Flags"
         Height          =   735
         Left            =   5790
         Picture         =   "FrmContAjuste.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   64
         Top             =   5490
         Width           =   900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Refazer Lançamentos C.Custos"
         ForeColor       =   &H00C000C0&
         Height          =   210
         Index           =   7
         Left            =   5400
         MaskColor       =   &H80000012&
         TabIndex        =   63
         Top             =   5010
         Width           =   2900
      End
      Begin VB.CheckBox ChkCCZero 
         Caption         =   "Eliminar C.CCustos Zerados"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   210
         Left            =   5400
         TabIndex        =   35
         Top             =   4810
         Value           =   1  'Checked
         Width           =   2900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Ajustar Lançamentos X Vínculos"
         ForeColor       =   &H000080FF&
         Height          =   210
         Index           =   0
         Left            =   8500
         MaskColor       =   &H80000012&
         TabIndex        =   28
         Top             =   4810
         Value           =   1  'Checked
         Width           =   2900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Ajustar Lançamentos X C.Custos"
         ForeColor       =   &H000080FF&
         Height          =   210
         Index           =   1
         Left            =   8500
         TabIndex        =   29
         Top             =   5010
         Value           =   1  'Checked
         Width           =   2900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Carga de Movimentações"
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
         Height          =   210
         Index           =   6
         Left            =   8500
         TabIndex        =   34
         Top             =   6010
         Value           =   1  'Checked
         Width           =   2900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Ajustar Saldos Iniciais e Finais"
         Height          =   210
         Index           =   5
         Left            =   8500
         TabIndex        =   33
         Top             =   5810
         Width           =   2900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Exclusão de C.Custos Desativados"
         Height          =   210
         Index           =   4
         Left            =   8500
         TabIndex        =   32
         Top             =   5610
         Width           =   2900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Classificações"
         Height          =   210
         Index           =   3
         Left            =   8500
         TabIndex        =   31
         Top             =   5410
         Width           =   2900
      End
      Begin VB.CheckBox ChkOpt 
         Caption         =   "Arredondamentos"
         Height          =   210
         Index           =   2
         Left            =   8500
         TabIndex        =   30
         Top             =   5210
         Width           =   2900
      End
      Begin VB.CommandButton CmdNovamente 
         Caption         =   "&Analisar"
         Height          =   1000
         Left            =   90
         Picture         =   "FrmContAjuste.frx":1604
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   5000
         Width           =   1100
      End
      Begin VB.CommandButton CmdTexto 
         Caption         =   "&Texto"
         Height          =   735
         Left            =   6720
         Picture         =   "FrmContAjuste.frx":1ECE
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   5490
         Width           =   900
      End
      Begin VB.ListBox ListaOk 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   3450
         TabIndex        =   62
         Top             =   5160
         Width           =   1800
      End
      Begin VB.CommandButton CmdAjustar 
         Caption         =   "&Ajustar"
         Height          =   1000
         Left            =   1200
         Picture         =   "FrmContAjuste.frx":21D8
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   5000
         Width           =   1100
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   2300
         Picture         =   "FrmContAjuste.frx":2AA2
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   5000
         Width           =   1100
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4700
         Left            =   690
         TabIndex        =   1
         Top             =   135
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   8290
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.01
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtDataMin 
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
            ForeColor       =   &H00004000&
            Height          =   315
            Left            =   1305
            Locked          =   -1  'True
            MaxLength       =   10
            TabIndex        =   20
            Top             =   4320
            Width           =   1000
         End
         Begin VB.TextBox TxtDataMax 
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
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2510
            MaxLength       =   10
            TabIndex        =   22
            ToolTipText     =   "Atenção !!! Só mude a data caso seja feito ajustes nos próximos meses até a presente data..."
            Top             =   4320
            Width           =   1000
         End
         Begin VB.ListBox ListaLancamento 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1410
            Left            =   5650
            TabIndex        =   37
            Top             =   435
            Width           =   4250
         End
         Begin VB.ListBox Lista 
            Height          =   1950
            Left            =   6855
            TabIndex        =   59
            Top             =   2265
            Width           =   3000
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   270
            Left            =   7230
            Top             =   4365
            Visible         =   0   'False
            Width           =   1980
            _ExtentX        =   3493
            _ExtentY        =   476
            ForeColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FillColor       =   255
            Picture         =   "FrmContAjuste.frx":336C
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Simples :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00400040&
            Height          =   210
            Left            =   195
            TabIndex        =   5
            Top             =   330
            Width           =   765
         End
         Begin VB.Label LblDataMax 
            AutoSize        =   -1  'True
            Caption         =   "LblDataMax"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   3570
            TabIndex        =   23
            Top             =   4350
            Width           =   840
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Mês/Ano  :"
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
            TabIndex        =   18
            Top             =   4320
            Width           =   870
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "à"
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
            Left            =   2370
            TabIndex        =   21
            Top             =   4380
            Width           =   90
         End
         Begin VB.Label LblLancamentoQtdDif 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2445
            TabIndex        =   10
            Top             =   640
            Width           =   900
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Quant"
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
            Left            =   1545
            TabIndex        =   2
            Top             =   90
            Width           =   900
         End
         Begin VB.Label Label21 
            Alignment       =   2  'Center
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Qtd.Dif."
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
            Left            =   2445
            TabIndex        =   3
            Top             =   90
            Width           =   900
         End
         Begin VB.Label LblLancamentoQtdVinculo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000C000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2445
            TabIndex        =   13
            Top             =   940
            Width           =   900
         End
         Begin VB.Label LblLancamentoQtd 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   1545
            TabIndex        =   9
            Top             =   640
            Width           =   900
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "C.Custo Crédito  :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   195
            Left            =   200
            TabIndex        =   17
            Top             =   1590
            Width           =   1440
         End
         Begin VB.Label LblLancamentoCCCred 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFC0&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   3350
            TabIndex        =   19
            Top             =   1560
            Width           =   2295
         End
         Begin VB.Label LblLancamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00008000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   3350
            TabIndex        =   11
            Top             =   640
            Width           =   2295
         End
         Begin VB.Label LblLancamentoVinculo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000C000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   3350
            TabIndex        =   14
            Top             =   940
            Width           =   2295
         End
         Begin VB.Label Label18 
            Caption         =   "Lançamentos :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00400040&
            Height          =   255
            Left            =   200
            TabIndex        =   8
            Top             =   615
            Width           =   1395
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Vínculos :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00400040&
            Height          =   210
            Left            =   200
            TabIndex        =   12
            Top             =   915
            Width           =   810
         End
         Begin VB.Label Label16 
            Alignment       =   2  'Center
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Lançamentos"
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
            Left            =   3350
            TabIndex        =   4
            Top             =   90
            Width           =   2295
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "C.Custo Débito  :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   195
            Left            =   200
            TabIndex        =   15
            Top             =   1215
            Width           =   1365
         End
         Begin VB.Label LblLancamentoCCDeb 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0080FF80&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   3350
            TabIndex        =   16
            Top             =   1260
            Width           =   2295
         End
         Begin VB.Label LblListaLancamento 
            Alignment       =   2  'Center
            BackColor       =   &H00400040&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "100 PRIMEIROS LANÇAMENTOS  COM DIFERENÇA"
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
            Left            =   5650
            TabIndex        =   36
            Top             =   150
            Width           =   4250
         End
         Begin VB.Line Line2 
            BorderColor     =   &H00FFFFFF&
            X1              =   0
            X2              =   10005
            Y1              =   1890
            Y2              =   1890
         End
         Begin VB.Line Line1 
            BorderColor     =   &H00808080&
            X1              =   0
            X2              =   10005
            Y1              =   1880
            Y2              =   1880
         End
         Begin VB.Label LblTimer 
            Alignment       =   2  'Center
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "00:00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   9225
            TabIndex        =   60
            Top             =   4365
            Width           =   600
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Atenção !  Se os saldos Iniciais não estiverem iguais o problema está em meses anteriores."
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   210
            TabIndex        =   38
            Top             =   1905
            Width           =   6615
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H00400040&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "CONTAS COM DIFERENÇA"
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
            Left            =   6855
            TabIndex        =   58
            Top             =   1980
            Width           =   3000
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H0080FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Iniciais"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2235
            TabIndex        =   47
            Top             =   3330
            Width           =   2295
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFF80&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Finais"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4530
            TabIndex        =   55
            Top             =   3330
            Width           =   2295
         End
         Begin VB.Label LbSdIniCC 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000C0C0&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2235
            TabIndex        =   50
            Top             =   3885
            Width           =   2295
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Saldos  C.C.  :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   195
            Left            =   210
            TabIndex        =   43
            Top             =   3885
            Width           =   1125
         End
         Begin VB.Label LbSdFinCC 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   4530
            TabIndex        =   57
            Top             =   3885
            Width           =   2295
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Saldos  :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00400040&
            Height          =   210
            Left            =   210
            TabIndex        =   42
            Top             =   3570
            Width           =   690
         End
         Begin VB.Label LbSdIni 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2235
            TabIndex        =   49
            Top             =   3585
            Width           =   2295
         End
         Begin VB.Label LbSdFin 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFF00&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   4530
            TabIndex        =   56
            Top             =   3585
            Width           =   2295
         End
         Begin VB.Label LbSdCreditoCC 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   4530
            TabIndex        =   54
            Top             =   2985
            Width           =   2295
         End
         Begin VB.Label LbSdDebitoCC 
            Alignment       =   1  'Right Justify
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2235
            TabIndex        =   46
            Top             =   2985
            Width           =   2295
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Resumo Contas C.C. :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   195
            Left            =   210
            TabIndex        =   41
            Top             =   2985
            Width           =   1740
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H00400000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Créditos"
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
            Left            =   4530
            TabIndex        =   51
            Top             =   2160
            Width           =   2295
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00000040&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Débitos"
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
            Left            =   2235
            TabIndex        =   44
            Top             =   2160
            Width           =   2295
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Resumo Contas :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00400040&
            Height          =   210
            Left            =   210
            TabIndex        =   40
            Top             =   2685
            Width           =   1410
         End
         Begin VB.Label Label5 
            Caption         =   "Lançamentos :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00400040&
            Height          =   255
            Left            =   210
            TabIndex        =   39
            Top             =   2385
            Width           =   1395
         End
         Begin VB.Label LbSdDebito 
            Alignment       =   1  'Right Justify
            BackColor       =   &H000000C0&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2235
            TabIndex        =   48
            Top             =   2685
            Width           =   2295
         End
         Begin VB.Label LbSdCredito 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C00000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   4530
            TabIndex        =   53
            Top             =   2685
            Width           =   2295
         End
         Begin VB.Label LblLcDebito 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00000080&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2235
            TabIndex        =   45
            Top             =   2385
            Width           =   2295
         End
         Begin VB.Label LblLcCredito 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00800000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   4530
            TabIndex        =   52
            Top             =   2385
            Width           =   2295
         End
         Begin VB.Label LblLancamentoPS 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   3350
            TabIndex        =   7
            Top             =   330
            Width           =   2295
         End
         Begin VB.Label LblLancamentoQtdPS 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00004000&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   1545
            TabIndex        =   6
            Top             =   330
            Width           =   900
         End
      End
      Begin VB.Label LblListaOk 
         Alignment       =   2  'Center
         BackColor       =   &H00400040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MESES A AJUSTAR"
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
         Left            =   3450
         TabIndex        =   61
         Top             =   4920
         Width           =   1800
      End
   End
End
Attribute VB_Name = "FrmContAjuste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim QtdMes As Integer
Dim QtdTotal As Integer
Dim Timex  As Variant
Dim Titulo As String
Dim MMAABase As String
Dim AjustarCCZeroOk As Boolean
Dim AjustarOk As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    '****************************************************************************
    FraHelp.Top = 0
    FraHelp.Left = 0
    '****************************************************************************
    Titulo = Me.Caption
    Termometro.Visible = False
    '****************************************************************************
    If UsuarioBanco = "PG" Then
       SQL = "ALTER TABLE Contlancamento ENABLE TRIGGER TRG_500"
    Else
       SQL = " ALTER TRIGGER TRG_500 ENABLE" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************
    If UsuarioBanco = "PG" Then
       SQL = "ALTER TABLE ContlancamentoCCusto ENABLE TRIGGER TRG_501"
    Else
       SQL = " ALTER TRIGGER TRG_501 ENABLE" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************
    TxtDataMin = Format(TblWorkEmp("Data"), "MM/YYYY")
    TxtDataMax = Format(TblWorkEmp("Data"), "MM/YYYY")
    LblDataMax.Caption = "<<< PREFERENCIALMENTE AJUSTE ATÉ:" + Format(Date, "MM/YYYY")
    '****************************************************************************
    If LblLcDebito = LbSdDebito And LblLcCredito = LbSdCredito Then CmdCancel.SetFocus
    '****************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************
    SQL = "SELECT Classificacao,Elementar FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor  =  " + MSqlStr("00000-0")
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    If TblCons.EOF Then
        SQL = "INSERT INTO ContPlano (Empresa,Redutor,Grupo,Classificacao,Descricao,Elementar,Nivel,UMovimento)  VALUES(" + MSqlStr(TblWorkEmp("Empresa")) + ",'00000-0','000000','00000000000','NÃO UTILIZADO','E','000',NULL)"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsSdoTmp = Nothing
    '****************************************************************************
    SQL = " UPDATE ContLancamento SET Vinculado = SUBSTR(Lote,1,1) WHERE Vinculado IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " UPDATE ContLancamento SET" + Chr(13)
    SQL = SQL + " Vinculado = SUBSTR(LOTE,1,1)" + Chr(13)
    SQL = SQL + " WHERE NVL(Vinculado,'X') <>  SUBSTR(LOTE,1,1)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " SELECT IntegracaoSuperus,IntegracaoSuperusContabil FROM CadEmpresaIntegracao" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    IntegracaoSuperusContabil = MNull(TblCons("IntegracaoSuperusContabil")) = "X"
    Set TblCons = Nothing
    If IntegracaoSuperusContabil = True Then
        '************************************************************************
        SQL = "UPDATE " + CaminhoSistemaTerceiros + ".Tb_Sl_LancCont_Capa SET " + Chr(13)
        SQL = SQL + " Efetivado = NULL" + Chr(13)
        SQL = SQL + " WHERE Efetivado IN (" + Chr(13)
        SQL = SQL + "                     SELECT Efetivado FROM " + CaminhoSistemaTerceiros + ".Tb_Sl_LancCont_Capa" + Chr(13)
        SQL = SQL + "                     MINUS" + Chr(13)
        SQL = SQL + "                     SELECT Registro FROM  ContLancamento" + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
    End If
    '****************************************************************************
    MMAABase = Format(TblWorkEmp("Data"), "MMYY")
    '****************************************************************************
    AjustarOk = False
    '****************************************************************************
    Totalizar
    '****************************************************************************
    If AjusteAutomatico = True Then
        FraCod.Enabled = False
        TxtDataMax.Enabled = False
        Me.ChkOpt(0).Value = 1
        Me.ChkOpt(1).Value = 1
        CmdAjustar_Click
        AjusteAutomatico = False
        TxtDataMax.SetFocus
    End If
    Me.ChkOpt(0).Value = 1
    Me.ChkOpt(1).Value = 1
    TxtDataMax.SetFocus
End Sub
Private Sub TxtHelp_Click()
    CmdHelp_Click
End Sub
Private Sub CmdHelp_Click()
    Ms = ""
    Ms = Ms + "ELIMINAR C.CCUSTOS ZERADOS:" + vbCrLf
    Ms = Ms + "     Será eliminado dos lançamentos C.Custo Zerado, e gerando o C.Custo Igual a Empresa de Origem no" + vbCrLf
    Ms = Ms + "     Lancamento." + vbCrLf
    Ms = Ms + "REFAZER LANÇAMENTOS C.CUSTOS:" + vbCrLf
    Ms = Ms + "     Será excluido todos os lançamentos C.Custo, e gerando os C.Custos Igual as Empresas de Origem" + vbCrLf
    Ms = Ms + "     nos Lancamentos.Executar somente quando houver alguma carga de lançamentos errada." + vbCrLf
    Ms = Ms + "AJUSTAR LANÇAMENTOS X VÍNCULOS:" + vbCrLf
    Ms = Ms + "     Caso houver algum lancamento sem Vínculo, será gerado um Vínculo na ContLancamentoVinculo para" + vbCrLf
    Ms = Ms + "     Igualar os valores das tres tabelas (Contlancamento x ContlancamentoVinculo x ContLancamentoCCusto)." + vbCrLf
    Ms = Ms + "AJUSTAR LANÇAMENTOS X C.CUSTOS:" + vbCrLf
    Ms = Ms + "     Caso houver algum lancamento sem C.Custo, será gerado os C.Custos na ContLancamentoCCusto Igual" + vbCrLf
    Ms = Ms + "     as Empresas de Origem para Igualar os  valores das tres tabelas (Contlancamento x " + vbCrLf
    Ms = Ms + "     ContlancamentoVinculo x ContLancamentoCCusto)." + vbCrLf
    Ms = Ms + "ARREDONDAMENTOS:" + vbCrLf
    Ms = Ms + "     Caso houver algum lancamento com mais de duas casas decimais o sistema arredondará para duas" + vbCrLf
    Ms = Ms + "     casas, isto pode ocorrer com valores de Icms, Inss e outros, normalmente já é tratado." + vbCrLf
    Ms = Ms + "CLASSIFICAÇÕES:" + vbCrLf
    Ms = Ms + "     Caso houver alguma alteração de Classificacao no Plano de Contas será necessário marcar este" + vbCrLf
    Ms = Ms + "     Flag para que seja ajustado também as tabelas totalizadoras (ContplanoSaldo e ContPlanoSaldoCC)." + vbCrLf
    Ms = Ms + "EXCLUSÃO DE C.CUSTOS DESATIVADOS:" + vbCrLf
    Ms = Ms + "     Caso houver Exclusão de Algum C.Custo no sistema, os Lançamentos que contem esse C.Custo serão" + vbCrLf
    Ms = Ms + "     Excluidos." + vbCrLf
    Ms = Ms + "AJUSTAR SALDOS INICIAIS E FINAIS:" + vbCrLf
    Ms = Ms + "     Serão ajustados os Saldos das tabelas (ContplanoSaldo e ContPlanoSaldoCC) atá a data final" + vbCrLf
    Ms = Ms + "     selecionada, pegando oo saldo final e descarregando no saldo inicial do mes subsequente," + vbCrLf
    Ms = Ms + "     esta função também é feita pelas Triggers TRG_500 e TRG_501." + vbCrLf
    Ms = Ms + "CARGA DAS MOVIMENTAÇÕES:" + vbCrLf
    Ms = Ms + "     Baseado no valores lançados a Dédito e Crédito serão descarregados nas contas os valores" + vbCrLf
    Ms = Ms + "     correspondentes nas tabelas totalizadoras (ContplanoSaldo e ContPlanoSaldoCC) e depois" + vbCrLf
    Ms = Ms + "     serão feitos os ajustes de saldos finais do mes correspondente e descarregando no mes" + vbCrLf
    Ms = Ms + "     subsequente como saldos iniciais e fará novamente o ajuste do saldo final até o ultimo" + vbCrLf
    Ms = Ms + "     mes selecionado." + vbCrLf
            
    TxtHelp = Ms
    
    If FraHelp.Visible = True Then FraHelp.Visible = False: Exit Sub
    If FraHelp.Visible = False Then FraHelp.Visible = True: Exit Sub
End Sub


Private Sub ChkOpt_Click(Index As Integer)
    If Index = 5 Or Index = 6 Then
        If ChkOpt(5).Value = 1 And ChkOpt(6).Value = 1 Then
           ChkOpt(5).Value = 0
        End If
    End If
    On Error Resume Next
    ListaOk.SetFocus
End Sub
Private Sub ListaOk_Click()
    TxtDataMin = Trim(ListaOk.List(ListaOk.ListIndex))
    TxtDataMax = Trim(ListaOk.List(ListaOk.ListIndex))
    '****************************************************************************
    MMAABase = Left(TxtDataMin, 2) + Right(TxtDataMin, 2)
    '****************************************************************************
    Totalizar
    '****************************************************************************
End Sub
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMin) <> 0 Then
        TxtDataMin = MFormat(TxtDataMin, "##/####")
    End If
    TxtDataMin.BackColor = &H80000005
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdAjustar.SetFocus
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMax) <> 0 Then
        TxtDataMax = MFormat(TxtDataMax, "##/####")
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub CmdNovamente_Click()
    '****************************************************************************
    Timex = Timer
    '****************************************************************************
    CmdNovamente.Enabled = False
    CmdAjustar.Enabled = False
    CmdTexto.Enabled = False
    CmdCancel.Enabled = False
    '****************************************************************************
    Totalizar
    '****************************************************************************
    Me.Caption = Titulo
End Sub
Private Sub CmdAjustar_Click()
    CmdNovamente.Enabled = False
    CmdAjustar.Enabled = False
    CmdTexto.Enabled = False
    CmdCancel.Enabled = False
    FraCod.Enabled = False
    TxtDataMax.Enabled = False
    AjustarCCZeroOk = False
    AjustarOk = True
    '****************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************
    SQL = " UPDATE ContLancamento SET" + Chr(13)
    SQL = SQL + " Origem = Empresa" + Chr(13)
    SQL = SQL + " WHERE Origem IS NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    Timex = Timer
    '****************************************************************************
    If ChkCCZero.Value = 1 Then AjustarCCZero
    If ChkOpt(0).Value = 1 Then AjustarVinculos
    If ChkOpt(1).Value = 1 Then AjustarCCustos
    If ChkOpt(2).Value = 1 Then AjustarArredondamento
    If ChkOpt(3).Value = 1 Then AjustarClassificacao
    If ChkOpt(4).Value = 1 Then AjustarCCusto
    If ChkOpt(5).Value = 1 Then AjustarSaldoInicial
    If ChkOpt(6).Value = 1 Then AjustarSaldoInicial: AjustarMovimentacao
    '****************************************************************************
    AjustarOk = False
    '****************************************************************************
    Totalizar
    '****************************************************************************
    Me.Caption = Titulo
    '****************************************************************************
    FraCod.Enabled = True
    TxtDataMax.Enabled = True
    '****************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub AjustarCCZero()
    '*****************************************************************************************************************************
    If ChkOpt(7).Value = False Then Exit Sub
    '*****************************************************************************************************************************
    MesBase = Format(TxtDataMin, "MMYY")
    '*****************************************************************************************************************************
    If AjustarCCZeroOk = True Then
       Totalizar
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
       SQL = "ALTER TABLE Contlancamento DISABLE TRIGGER TRG_500"
       AbreTabela.SqlSELECT (SQL)
       SQL = "ALTER TABLE Contlancamento DISABLE TRIGGER TRG_501"
       AbreTabela.SqlSELECT (SQL)
    Else
       SQL = " ALTER TRIGGER TRG_500 DISABLE" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
       SQL = " ALTER TRIGGER TRG_501 DISABLE" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '*************************************************************************************************************************
        Me.Caption = UCase("C.CUSTOS ZERADOS: " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = " DELETE ContLancamentoCCusto" + Chr(13)
        SQL = SQL + " WHERE Registro IN (SELECT Registro" + Chr(13)
        SQL = SQL + "                    FROM  ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                    AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
       'SQL = SQL + " AND   (Registro,CCusto) NOT IN (" + Chr(13)
       'SQL = SQL + "                                 SELECT Registro,'000'||Origem" + Chr(13)
       'SQL = SQL + "                                 FROM  ContLancamento" + Chr(13)
       'SQL = SQL + "                                 WHERE Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
       'SQL = SQL + "                                 AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
       'SQL = SQL + "                                )"
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " DELETE ContLancamentoCCusto" + Chr(13)
        SQL = SQL + " WHERE Registro IN (" + Chr(13)
        SQL = SQL + "                    SELECT L.Registro FROM ContLancamento L,ContLancamentoCCusto C" + Chr(13)
        SQL = SQL + "                    WHERE  L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                    AND    L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND    L.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                    AND    C.CCUSTO = '00000'" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
       'SQL = " DELETE ContLancamentoCCusto" + Chr(13)
       'SQL = SQL + " WHERE Registro IN (" + Chr(13)
       'SQL = SQL + "                     SELECT Registro" + Chr(13)
       'SQL = SQL + "                     FROM   (" + Chr(13)
       'SQL = SQL + "                             SELECT Registro," + Chr(13)
       'SQL = SQL + "                             SUM (Valor) AS Valor," + Chr(13)
       'SQL = SQL + "                             SUM (Debito) AS Debito," + Chr(13)
       'SQL = SQL + "                             SUM (Credito) AS Credito" + Chr(13)
       'SQL = SQL + "                             FROM   (" + Chr(13)
       'SQL = SQL + "                                     SELECT Registro,Valor,0 AS Debito,0 AS Credito" + Chr(13)
       'SQL = SQL + "                                     FROM   ContLancamento" + Chr(13)
       'SQL = SQL + "                                     WHERE Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
       'SQL = SQL + "                                     AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
       'SQL = SQL + "                                     UNION" + Chr(13)
       'SQL = SQL + "                                     SELECT" + Chr(13)
       'SQL = SQL + "                                     Registro," + Chr(13)
       'SQL = SQL + "                                     0 AS Valor," + Chr(13)
       'SQL = SQL + "                                     DECODE (DC,'D',Valor,0) AS Debito," + Chr(13)
       'SQL = SQL + "                                     DECODE (DC,'C',Valor,0) AS Credito" + Chr(13)
       'SQL = SQL + "                                     FROM   ContLancamentoCCusto" + Chr(13)
       'SQL = SQL + "                                     WHERE Registro IN (SELECT Registro" + Chr(13)
       'SQL = SQL + "                                                        FROM   ContLancamento" + Chr(13)
       'SQL = SQL + "                                                        WHERE Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
       'SQL = SQL + "                                                        AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
       'SQL = SQL + "                                                       )" + Chr(13)
       'SQL = SQL + "                                    ) A" + Chr(13)
       'SQL = SQL + "                             GROUP BY Registro" + Chr(13)
       'SQL = SQL + "                                ) B" + Chr(13)
       'SQL = SQL + "                     WHERE Valor<>Debito" + Chr(13)
       'SQL = SQL + "                     OR    Valor<>Credito" + Chr(13)
       'SQL = SQL + "                     )" + Chr(13)
       'AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Sequencia," + Chr(13)
        SQL = SQL + " CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DC)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " '00001' AS Sequencia," + Chr(13)
        SQL = SQL + " '000'||Origem AS CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " 'D'" + Chr(13)
        SQL = SQL + " FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " AND   Debite <> '00000-0'" + Chr(13)
        SQL = SQL + " AND   Registro IN (SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                    MINUS" + Chr(13)
        SQL = SQL + "                    SELECT Registro FROM ContLancamentoCCusto" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Sequencia = '00001'" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Sequencia," + Chr(13)
        SQL = SQL + " CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DC)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " CASE WHEN Debite = '00000-0'" + Chr(13)
        SQL = SQL + "      THEN '00001'" + Chr(13)
        SQL = SQL + "      ELSE '00002'" + Chr(13)
        SQL = SQL + " END  AS Sequencia," + Chr(13)
        SQL = SQL + " '000'||Origem AS CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " 'C'" + Chr(13)
        SQL = SQL + " FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " AND   Credite <> '00000-0'" + Chr(13)
        SQL = SQL + " AND   Registro IN (SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                    MINUS" + Chr(13)
        SQL = SQL + "                    SELECT Registro FROM ContLancamentoCCusto" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Sequencia = '00002'" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        MesBase = MDataPrx(MesBase)
        '*************************************************************************************************************************
        If AjustarCCZeroOk = True Then GoTo ExitSub
    Wend
    '*****************************************************************************************************************************
ExitSub:
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
       SQL = "ALTER TABLE Contlancamento ENABLE TRIGGER TRG_500"
       AbreTabela.SqlSELECT (SQL)
       SQL = "ALTER TABLE Contlancamento ENABLE TRIGGER TRG_501"
       AbreTabela.SqlSELECT (SQL)
    Else
       SQL = " ALTER TRIGGER TRG_500 ENABLE" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
       SQL = " ALTER TRIGGER TRG_501 ENABLE" + Chr(13)
       AbreTabela.SqlSELECT (SQL)
    End If
    
    '*****************************************************************************************************************************
End Sub
Private Sub AjustarVinculos()
    '***************************************************************************
     MesBase = Format(TxtDataMin, "MMYY")
     '***************************************************************************
     While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '************************************************************************
        Me.Caption = UCase("VINCULOS DE LANÇAMENTOS: " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " INSERT INTO ContLancamentoVinculo (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Sequencia," + Chr(13)
        SQL = SQL + " Tipo," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " EmprReg," + Chr(13)
        SQL = SQL + " Documento," + Chr(13)
        SQL = SQL + " RefReg," + Chr(13)
        SQL = SQL + " RefCod," + Chr(13)
        SQL = SQL + " RefNom," + Chr(13)
        SQL = SQL + " RefCpf," + Chr(13)
        SQL = SQL + " RefAux," + Chr(13)
        SQL = SQL + " ValorDoc," + Chr(13)
        SQL = SQL + " RefTipo)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " '00001' AS Sequencia," + Chr(13)
        SQL = SQL + " '00' AS Tipo," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " Empresa AS EmprReg," + Chr(13)
        SQL = SQL + " '' AS Documento," + Chr(13)
        SQL = SQL + " '00000' AS RefReg," + Chr(13)
        SQL = SQL + " '' AS RefCod," + Chr(13)
        SQL = SQL + " '' AS RefNom," + Chr(13)
        SQL = SQL + " '' AS RefCpf," + Chr(13)
        SQL = SQL + " '' AS RefAux," + Chr(13)
        SQL = SQL + " 0  AS ValorDoc," + Chr(13)
        SQL = SQL + " '' AS RefTipo" + Chr(13)
        SQL = SQL + " FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " AND   Registro IN (SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                    MINUS" + Chr(13)
        SQL = SQL + "                    SELECT Registro FROM ContLancamentoVinculo" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************
     Wend
End Sub
Private Sub AjustarCCustos()
    '***************************************************************************
    Exit Sub
    '***************************************************************************
     MesBase = Format(TxtDataMin, "MMYY")
     '***************************************************************************
     While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '************************************************************************
        Me.Caption = UCase("C.CUSTOS DE LANÇAMENTOS: " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Sequencia," + Chr(13)
        SQL = SQL + " CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DC)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " '00001' AS Sequencia," + Chr(13)
        SQL = SQL + " '000'||Origem AS CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " 'D'" + Chr(13)
        SQL = SQL + " FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " AND   Registro IN (SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                    MINUS" + Chr(13)
        SQL = SQL + "                    SELECT Registro FROM ContLancamentoCCusto" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Sequencia = '00001'" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " INSERT INTO ContLancamentoCCusto (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Sequencia," + Chr(13)
        SQL = SQL + " CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " DC)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " CASE WHEN Debite = '00000-0'" + Chr(13)
        SQL = SQL + "      THEN '00001'" + Chr(13)
        SQL = SQL + "      ELSE '00002'" + Chr(13)
        SQL = SQL + " END  AS Sequencia," + Chr(13)
        SQL = SQL + " '000'||Origem AS CCusto," + Chr(13)
        SQL = SQL + " Valor," + Chr(13)
        SQL = SQL + " 'C'" + Chr(13)
        SQL = SQL + " FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " AND   Registro IN (SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                    MINUS" + Chr(13)
        SQL = SQL + "                    SELECT Registro FROM ContLancamentoCCusto" + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Sequencia = '00002'" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************
     Wend
End Sub
Private Sub AjustarArredondamento()
     '***************************************************************************
     MesBase = Format(TxtDataMin, "MMYY")
     '***************************************************************************
     While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '************************************************************************
        Me.Caption = UCase("ARREDONDAMENTO DE VALORES CONTLANCAMENTO : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContLancamento SET " + Chr(13)
        SQL = SQL + " Valor = ROUND(Valor,2)" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " AND   Valor <> ROUND(Valor,2)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("ARREDONDAMENTO DE VALORES CONTLANCAMENTOVINCULO : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContLancamentoVinculo SET " + Chr(13)
        SQL = SQL + " Valor = ROUND(Valor,2)" + Chr(13)
        SQL = SQL + " WHERE Registro IN(" + Chr(13)
        SQL = SQL + "                   SELECT Registro FROM ContLancamento" + Chr(13)
        SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + " AND   Valor <> ROUND(Valor,2)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("AJUSTANDO ARREDONDAMENTO DE C.CUSTOS : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " UPDATE ContLancamentoCCusto SET Valor = ROUND(Valor,2)" + Chr(13)
        SQL = SQL + " WHERE (Registro,Empresa) IN (SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
        SQL = SQL + "                              WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                              AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                             )"
        SQL = SQL + " AND   Valor <> ROUND(Valor,2)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoInicial = ROUND(SaldoInicial,2)," + Chr(13)
        SQL = SQL + " Debito = ROUND(Debito,2)," + Chr(13)
        SQL = SQL + " Credito = ROUND(Credito,2)" + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoFinal = SaldoInicial - Debito + Credito" + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        
        SQL = " UPDATE ContPlanoSaldoCC SET " + Chr(13)
        SQL = SQL + " SaldoInicial = ROUND(SaldoInicial,2)," + Chr(13)
        SQL = SQL + " Debito = ROUND(Debito,2)," + Chr(13)
        SQL = SQL + " Credito = ROUND(Credito,2)" + Chr(13)
        SQL = SQL + " WHERE  Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(MesBase) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " UPDATE ContPlanoSaldoCC SET " + Chr(13)
        SQL = SQL + " SaldoFinal = SaldoInicial - Debito + Credito" + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************
     Wend
End Sub
Private Sub AjustarClassificacao()
     '***************************************************************************
     MesBase = Format(TxtDataMin, "MMYY")
     '***************************************************************************
     While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '************************************************************************
        Me.Caption = UCase("AJUSTANDO CLASSIFICAÇÕES ACUMULADO : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " UPDATE  ContPlanoSaldo SET" + Chr(13)
        SQL = SQL + " Classificacao = (SELECT  ContPlano.Classificacao FROM  ContPlano" + Chr(13)
        SQL = SQL + "                  WHERE ContPlanoSaldo.Redutor = ContPlano.Redutor" + Chr(13)
        SQL = SQL + "                  AND   ContPlanoSaldo.Empresa = ContPlano.Empresa)" + Chr(13)
        SQL = SQL + " WHERE EXISTS   (SELECT 1 FROM ContPlano" + Chr(13)
        SQL = SQL + "                 WHERE ContPlanoSaldo.Redutor = ContPlano.Redutor" + Chr(13)
        SQL = SQL + "                 AND   ContPlanoSaldo.Empresa = ContPlano.Empresa" + Chr(13)
        SQL = SQL + "                 AND   ContPlanoSaldo.Classificacao <> ContPlano.Classificacao" + Chr(13)
        SQL = SQL + "                )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("AJUSTANDO CLASSIFICAÇÕES C.CUSTO : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " UPDATE  ContPlanoSaldoCC SET" + Chr(13)
        SQL = SQL + " Classificacao = (SELECT  ContPlano.Classificacao FROM  ContPlano" + Chr(13)
        SQL = SQL + "                  WHERE ContPlanoSaldoCC.Redutor = ContPlano.Redutor" + Chr(13)
        SQL = SQL + "                  AND   ContPlanoSaldoCC.Empresa = ContPlano.Empresa)" + Chr(13)
        SQL = SQL + " WHERE EXISTS   (SELECT 1 FROM ContPlano" + Chr(13)
        SQL = SQL + "                 WHERE ContPlanoSaldoCC.Redutor = ContPlano.Redutor" + Chr(13)
        SQL = SQL + "                 AND   ContPlanoSaldoCC.Empresa = ContPlano.Empresa" + Chr(13)
        SQL = SQL + "                 AND   ContPlanoSaldoCC.Classificacao <> ContPlano.Classificacao" + Chr(13)
        SQL = SQL + "                )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************
     Wend
End Sub
Private Sub AjustarCCusto()
     '***************************************************************************
     MesBase = Format(TxtDataMin, "MMYY")
     '***************************************************************************
     While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '************************************************************************
        Me.Caption = UCase("AJUSTANDO CLASSIFICAÇÕES ACUMULADO : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " DELETE ContPlanoSaldoCC " + Chr(13)
        SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno  =  " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   CCusto  IN (SELECT Codigo FROM CadCCusto " + Chr(13)
        SQL = SQL + "                   MINUS" + Chr(13)
        SQL = SQL + "                   SELECT CCusto FROM ContPlanoSaldoCC " + Chr(13)
        SQL = SQL + "                   WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   AND   MesAno  =  " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + "                  )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************
     Wend
End Sub
Private Sub AjustarSaldoInicial()
    '*****************************************************************************************************************************
    MesBase = Format(TxtDataMin, "MMYY")
    '*****************************************************************************************************************************
    While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '*************************************************************************************************************************
        Me.Caption = UCase("AJUSTANDO SALDO : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = " UPDATE contPlanoSaldo A SET" + Chr(13)
        SQL = SQL + " Classificacao = (SELECT Classificacao" + Chr(13)
        SQL = SQL + "                  FROM  ContPlano" + Chr(13)
        SQL = SQL + "                  WHERE A.Redutor = Redutor" + Chr(13)
        SQL = SQL + "                  AND   Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  AND   A.Classificacao <> Classificacao" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + " WHERE EXISTS (" + Chr(13)
        SQL = SQL + "                SELECT 1" + Chr(13)
        SQL = SQL + "                  FROM  ContPlano" + Chr(13)
        SQL = SQL + "                  WHERE A.Redutor = Redutor" + Chr(13)
        SQL = SQL + "                  AND   Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  AND   A.Classificacao <> Classificacao" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " AND    Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    MesAno = " + MSqlStr(MesBase) + Chr(13)
        '*************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE ContPlanoSaldo A SET" + Chr(13)
        SQL = SQL + "  SaldoInicial = (SELECT SaldoFinal" + Chr(13)
        SQL = SQL + "                  FROM  ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                  WHERE A.Empresa = Empresa" + Chr(13)
        SQL = SQL + "                  AND   MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                  AND   A.Classificacao = Classificacao" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + "  WHERE EXISTS (" + Chr(13)
        SQL = SQL + "                SELECT 1" + Chr(13)
        SQL = SQL + "                FROM  ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                WHERE A.Empresa = Empresa" + Chr(13)
        SQL = SQL + "                AND   MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                AND   A.Classificacao = Classificacao" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + " AND   Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        '*************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = " UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
        '*************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        Me.Caption = UCase("ANALISANDO C.CUSTO : " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = " SELECT DISTINCT CCusto " + Chr(13)
        SQL = SQL + " FROM ContLancamentoCCusto" + Chr(13)
        SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " ORDER BY CCusto"
        Set TblConsCC = AbreTabela.SqlSELECT(SQL): DoEvents
        If Not (TblConsCC.EOF) Then
            TblConsCC.MoveFirst
            While Not (TblConsCC.EOF)
                '*****************************************************************************************************************
                Me.Caption = UCase("AJUSTANDO SALDO C.CUSTO  ... " + MesBase + "    " + TblConsCC("CCusto"))
                LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                '*****************************************************************************************************************
                SQL = " UPDATE contPlanoSaldoCC A SET" + Chr(13)
                SQL = SQL + " Classificacao = (SELECT Classificacao" + Chr(13)
                SQL = SQL + "                  FROM  ContPlano" + Chr(13)
                SQL = SQL + "                  WHERE A.Redutor = Redutor" + Chr(13)
                SQL = SQL + "                  AND   Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                  AND   A.Classificacao <> Classificacao" + Chr(13)
                SQL = SQL + "                 )" + Chr(13)
                SQL = SQL + " WHERE EXISTS (" + Chr(13)
                SQL = SQL + "                SELECT 1" + Chr(13)
                SQL = SQL + "                  FROM  ContPlano" + Chr(13)
                SQL = SQL + "                  WHERE A.Redutor = Redutor" + Chr(13)
                SQL = SQL + "                  AND   Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                  AND   A.Classificacao <> Classificacao" + Chr(13)
                SQL = SQL + "              )" + Chr(13)
                SQL = SQL + " AND    Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND    MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND    CCusto =  " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                '*****************************************************************************************************************
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = " UPDATE ContPlanoSaldoCC A SET" + Chr(13)
                SQL = SQL + "  SaldoInicial = (SELECT SaldoFinal" + Chr(13)
                SQL = SQL + "                  FROM  ContPlanoSaldoCC" + Chr(13)
                SQL = SQL + "                  WHERE A.Empresa = Empresa" + Chr(13)
                SQL = SQL + "                  AND   MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + "                  AND   CCusto =  " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                SQL = SQL + "                  AND   A.Classificacao = Classificacao" + Chr(13)
                SQL = SQL + "                 )" + Chr(13)
                SQL = SQL + "  WHERE EXISTS (" + Chr(13)
                SQL = SQL + "                SELECT 1" + Chr(13)
                SQL = SQL + "                FROM  ContPlanoSaldoCC" + Chr(13)
                SQL = SQL + "                WHERE A.Empresa = Empresa" + Chr(13)
                SQL = SQL + "                AND   MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + "                AND   CCusto =  " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                SQL = SQL + "                AND   A.Classificacao = Classificacao" + Chr(13)
                SQL = SQL + "               )" + Chr(13)
                SQL = SQL + " AND   Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND   CCusto =  " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                '*****************************************************************************************************************
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                SQL = " UPDATE ContPlanoSaldoCC SET " + Chr(13)
                SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
                SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND   CCusto =  " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
                '*****************************************************************************************************************
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                TblConsCC.MoveNext
            Wend
        End If
        Set TblConsCC = Nothing: DoEvents
        '*************************************************************************************************************************
        SQL = " DELETE ContLancamentoAlterado" + Chr(13)
        SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND    Alterado = " + MSqlStr(MesBase) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        SQL = "SELECT COUNT(*)" + Chr(13)
        SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgOk
        Set TblCons = Nothing
        '*************************************************************************************************************************
        For A = 0 To ListaOk.ListCount - 1
            If InStr(ListaOk.List(A), Left(MesBase, 2) + "/20" + Right(MesBase, 2)) <> 0 Then
                ListaOk.RemoveItem (A)
                Exit For
            End If
        Next A
        '*************************************************************************************************************************
        MesBase = MDataPrx(MesBase)
        '*************************************************************************************************************************
    Wend
End Sub
Private Sub AjustarMovimentacao()
    '***************************************************************************
    MesBase = Format(TxtDataMin, "MMYY")
    '***************************************************************************
    DataMin = TxtDataMin
    '***************************************************************************
    While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '************************************************************************
        TxtDataMin = Left(MesBase, 2) + "/20" + Right(MesBase, 2)
        '************************************************************************
        MMAABase = MesBase
        '************************************************************************
        AjustarCCZeroOk = True
        '************************************************************************
        AjustarCCZero
        '************************************************************************
        AjustarCCZeroOk = False
        '************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************
        TxtDataMin = DataMin
        '************************************************************************
        Me.Caption = UCase("ANALISANDO CONTAS MOVIMENTADAS : (" + MesBase + ")")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoTmp NOLOGGING AS" + Chr(13)
        SQL = SQL + " SELECT Debite AS Redutor FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT Credite AS Redutor FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " CREATE INDEX ContLancamentoTmp_Redutor ON " + "T" + UsuarioCodigo + "_ContLancamentoTmp (Redutor) COMPUTE STATISTICS NOLOGGING"
        '************************************************************************
        Termometro.Value = 0
        Termometro.Visible = False
        '************************************************************************
        Me.Caption = UCase("GERANDO REGISTROS : (" + MesBase + ")")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " INSERT INTO ContPlanoSaldo (" + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " MesAno," + Chr(13)
        SQL = SQL + " SaldoInicial," + Chr(13)
        SQL = SQL + " Debito," + Chr(13)
        SQL = SQL + " Credito," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Redutor, " + Chr(13)
        SQL = SQL + " Empresa, " + Chr(13)
        SQL = SQL + MSqlStr(MesBase) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar " + Chr(13)
        SQL = SQL + " FROM  ContPlano" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Redutor IN (SELECT Redutor FROM ContPlano" + Chr(13)
        SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
       'SQL = SQL + "                   AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
        SQL = SQL + "                   MINUS" + Chr(13)
        SQL = SQL + "                   SELECT Redutor FROM ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                   AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
       'SQL = SQL + "                   AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
        SQL = SQL + "                   )"
        AbreTabela.SqlSELECT (SQL): DoEvents
        '************************************************************************
        Me.Caption = UCase("ANALISANDO C.CUSTO : (" + MesBase + ")")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " SELECT CCusto " + Chr(13)
        SQL = SQL + "       FROM ContLancamentoCCusto" + Chr(13)
        SQL = SQL + "       WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "       GROUP BY CCusto" + Chr(13)
        SQL = SQL + "       ORDER BY CCusto"
        '************************************************************************
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        '************************************************************************
        Set TblConsCC = AbreTabela.SqlSELECT(SQL): DoEvents
        '************************************************************************
        If Not (TblConsCC.EOF) Then
            TblConsCC.MoveFirst
            While Not (TblConsCC.EOF)
                '****************************************************************
                Termometro.Value = Termometro.Value + 1: DoEvents
                '****************************************************************
                Me.Caption = UCase("GERANDO REGISTROS C.CUSTO - " + TblConsCC("CCusto") + " : (" + MesBase + ")")
                LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                '****************************************************************
                SQL = " INSERT INTO ContPlanoSaldoCC (" + Chr(13)
                SQL = SQL + " Redutor," + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " MesAno," + Chr(13)
                SQL = SQL + " SaldoInicial," + Chr(13)
                SQL = SQL + " Debito," + Chr(13)
                SQL = SQL + " Credito," + Chr(13)
                SQL = SQL + " SaldoFinal," + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Elementar)" + Chr(13)
                SQL = SQL + " SELECT " + Chr(13)
                SQL = SQL + " Redutor, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + MSqlStr(TblConsCC("CCusto")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(MesBase) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Elementar " + Chr(13)
                SQL = SQL + " FROM  ContPlano" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Redutor IN (SELECT Redutor FROM ContPlano" + Chr(13)
                SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
               'SQL = SQL + "                   AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
                SQL = SQL + "                   MINUS" + Chr(13)
                SQL = SQL + "                   SELECT Redutor FROM ContPlanoSaldoCC" + Chr(13)
                SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                   AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + "                   AND   CCusto = " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
               'SQL = SQL + "                   AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
                SQL = SQL + "                   )"
                AbreTabela.SqlSELECT (SQL): DoEvents
                '****************************************************************
                TblConsCC.MoveNext
                '****************************************************************
            Wend
        End If
        Set TblConsCC = Nothing: DoEvents
        '************************************************************************
        SQL = "DELETE ContLancamentoAlterado" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Alterado = " + MSqlStr(MesBase)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = "SELECT COUNT(*)" + Chr(13)
        SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgOk
        Set TblCons = Nothing
        '************************************************************************
        For A = 0 To ListaOk.ListCount - 1
            If InStr(ListaOk.List(A), Left(MesBase, 2) + "/20" + Right(MesBase, 2)) <> 0 Then
               ListaOk.RemoveItem (A)
               Exit For
            End If
        Next A
        '************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************
    Wend
    '****************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************
    TxtDataMin = Format(TblWorkEmp("Data"), "MM/YYYY")
    '****************************************************************************
    MMAABase = Left(TxtDataMin, 2) + Right(TxtDataMin, 2)
    '****************************************************************************
    Totalizar
    '****************************************************************************
    Termometro.Value = 0
    Termometro.Visible = False
    '****************************************************************************
    Me.Caption = UCase("ANALISANDO TABELA DE LANÇAMENTO CUMULATICOS")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '****************************************************************************
    Me.Caption = UCase("ANALISANDO TABELA DE LANÇAMENTO C.CUSTO CUMULATICOS")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '****************************************************************************
    '****************************************************************************
    '****************************************************************************
     MesBase = Format(TxtDataMin, "MMYY")
     '***************************************************************************
     Screen.MousePointer = vbHourglass
     '***************************************************************************
     While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
            '********************************************************************
            Me.Caption = UCase("ELIMINANDO CCUSTO 00000")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = "DELETE ContLancamentoCCusto" + Chr(13)
            SQL = SQL + " WHERE Registro IN (SELECT Registro" + Chr(13)
            SQL = SQL + "                    FROM ContLancamento" + Chr(13)
            SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
            SQL = SQL + "                   )" + Chr(13)
            SQL = SQL + " AND   CCusto = " + MSqlStr("00000")
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = "DELETE ContPlanoSaldoCC" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
            SQL = SQL + " AND   CCusto = " + MSqlStr("00000")
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            

            '********************************************************************
            Me.Caption = UCase("TRANSFERINDO SALDOS INICIAIS")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            If UsuarioBanco = "PG" Then
                SQL = " UPDATE ContPlanoSaldo A" + Chr(13)
                SQL = SQL + " SET    SaldoInicial = B.SaldoFinal" + Chr(13)
                SQL = SQL + " FROM   ContPlanoSaldo B" + Chr(13)
                SQL = SQL + " WHERE A.Empresa =  B.Empresa" + Chr(13)
                SQL = SQL + " AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + " AND   A.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   A.MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND   A.SaldoInicial<>B.SaldoFinal" + Chr(13)
            Else
                SQL = "UPDATE ContPlanoSaldo INICIAL SET" + Chr(13)
                SQL = SQL + " INICIAL.SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
                SQL = SQL + "                             FROM  ContPlanoSaldo FINAL" + Chr(13)
                SQL = SQL + "                             WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
                SQL = SQL + "                             AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                             AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + "                            ),0)" + Chr(13)
                SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND   NVL(INICIAL.SaldoInicial,0) <> NVL((SELECT FINAL.SaldoFinal " + Chr(13)
                SQL = SQL + "                                           FROM  ContPlanoSaldo FINAL" + Chr(13)
                SQL = SQL + "                                           WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
                SQL = SQL + "                                           AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                                           AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + "                                         ),0)" + Chr(13)
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            Me.Caption = UCase("TRANSFERINDO SALDOS INICIAIS CCUSTO")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            If UsuarioBanco = "PG" Then
                SQL = " UPDATE ContPlanoSaldoCC A" + Chr(13)
                SQL = SQL + " SET    SaldoInicial = B.SaldoFinal" + Chr(13)
                SQL = SQL + " FROM   ContPlanoSaldoCC B" + Chr(13)
                SQL = SQL + " WHERE A.Empresa =  B.Empresa" + Chr(13)
                SQL = SQL + " AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + " AND   A.CCusto = B.CCusto" + Chr(13)
                SQL = SQL + " AND   B.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + " AND   A.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   A.MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND   A.SaldoInicial<>B.SaldoFinal" + Chr(13)
            Else
                SQL = "UPDATE ContPlanoSaldoCC INICIAL SET" + Chr(13)
                SQL = SQL + " INICIAL.SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
                SQL = SQL + "                             FROM  ContPlanoSaldoCC FINAL" + Chr(13)
                SQL = SQL + "                             WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
                SQL = SQL + "                             AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                             AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + "                             AND   FINAL.CCusto = INICIAL.CCusto" + Chr(13)
                SQL = SQL + "                            ),0)" + Chr(13)
                SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND   NVL(INICIAL.SaldoInicial,0) <> NVL((SELECT FINAL.SaldoFinal " + Chr(13)
                SQL = SQL + "                                           FROM  ContPlanoSaldoCC FINAL" + Chr(13)
                SQL = SQL + "                                           WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
                SQL = SQL + "                                           AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                                           AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + "                                           AND   FINAL.CCusto = INICIAL.CCusto" + Chr(13)
                SQL = SQL + "                                         ),0)" + Chr(13)
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            Me.Caption = UCase("ZERANDO SALDOS DO MES : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = " UPDATE ContPlanoSaldo SET " + Chr(13)
            SQL = SQL + " Debito  = 0," + Chr(13)
            SQL = SQL + " Credito = 0," + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoInicial" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
            AbreTabela.SqlSELECT (SQL): DoEvents
            '********************************************************************
            Me.Caption = UCase("ZERANDO SALDOS C.CUSTO DO MES : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = " UPDATE ContPlanoSaldoCC SET " + Chr(13)
            SQL = SQL + " Debito  = 0," + Chr(13)
            SQL = SQL + " Credito = 0," + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoInicial" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
            AbreTabela.SqlSELECT (SQL): DoEvents
            '********************************************************************
            SQL = " SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " FROM ContLancamento" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
            SQL = SQL + " AND   (Debite = '00000-0' OR Credite  = '00000-0')"
            Set TblConsZer = AbreTabela.SqlSELECT(SQL): DoEvents
            If TblConsZer(0) = 0 Then
                '****************************************************************
                Me.Caption = UCase("ZERANDO CUMULATIVO REDUTOR : 00000-0 : (" + MesBase + ")")
                LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                '****************************************************************
                SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
                SQL = SQL + " SaldoInicial = 0," + Chr(13)
                SQL = SQL + " Debito = 0," + Chr(13)
                SQL = SQL + " Credito = 0," + Chr(13)
                SQL = SQL + " SaldoFinal = 0" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Redutor = '00000-0'" + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************
                Me.Caption = UCase("ZERANDO CUMULATIVO C.CUSTO REDUTOR : 00000-0 : (" + MesBase + ")")
                LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                '****************************************************************
                SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
                SQL = SQL + " SaldoInicial = 0," + Chr(13)
                SQL = SQL + " Debito = 0," + Chr(13)
                SQL = SQL + " Credito = 0," + Chr(13)
                SQL = SQL + " SaldoFinal = 0" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Redutor = '00000-0'" + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************
            End If
            '********************************************************************
            Set TblConsZer = Nothing
            '********************************************************************
            '********************************************************************
            '********************************************************************
            
            Me.Caption = UCase("AJUSTANDO DÉBITOS : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
            SQL = SQL + " AS SELECT " + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
            SQL = SQL + MSqlStr(MesBase) + " AS MesAno , " + Chr(13)
            SQL = SQL + " Debite AS Redutor ,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
            SQL = SQL + " WHERE ContLancamento.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   ContLancamento.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
            SQL = SQL + " GROUP BY  Empresa,Debite" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE INDEX TotalTmp_Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            If UsuarioBanco = "PG" Then
                SQL = " UPDATE ContPlanoSaldo A" + Chr(13)
                SQL = SQL + " SET    Debito = B.Valor" + Chr(13)
                SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + " WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + " AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + " AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + " AND   EXISTS (SELECT 1" + Chr(13)
                SQL = SQL + "                FROM  " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + "                WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + "                AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + "                AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + "              )" + Chr(13)
            Else
                SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
                SQL = SQL + " Debito = (SELECT TT.Valor" + Chr(13)
                SQL = SQL + "             FROM " + Chr(13)
                SQL = SQL + "             " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
                SQL = SQL + "             WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldo.MesAno = TT.MesAno"
                SQL = SQL + "            )" + Chr(13)
                SQL = SQL + " WHERE EXISTS (" + Chr(13)
                SQL = SQL + "              SELECT 1 " + Chr(13)
                SQL = SQL + "              FROM " + Chr(13)
                SQL = SQL + "             " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
                SQL = SQL + "             WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldo.MesAno = TT.MesAno"
                SQL = SQL + "            )" + Chr(13)
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            Me.Caption = UCase("AJUSTANDO CRÉDITOS : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
            SQL = SQL + " AS  " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
            SQL = SQL + MSqlStr(MesBase) + " AS MesAno , " + Chr(13)
            SQL = SQL + " Credite AS Redutor ,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
            SQL = SQL + " WHERE ContLancamento.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   ContLancamento.Data BETWEEN  " + MSqlDat(MDataPri(MesBase)) + " AND " + MSqlDat(MDataUlt(MesBase)) + Chr(13)
            SQL = SQL + " GROUP BY  Empresa,Credite" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE INDEX TotalTmp_Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            If UsuarioBanco = "PG" Then
                SQL = " UPDATE ContPlanoSaldo A" + Chr(13)
                SQL = SQL + " SET    Credito = B.Valor" + Chr(13)
                SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + " WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + " AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + " AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + " AND   EXISTS (SELECT 1" + Chr(13)
                SQL = SQL + "                FROM  " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + "                WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + "                AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + "                AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + "              )" + Chr(13)
            Else
                SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
                SQL = SQL + " Credito = (SELECT TT.Valor" + Chr(13)
                SQL = SQL + "             FROM " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
                SQL = SQL + "             WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldo.MesAno = TT.MesAno"
                SQL = SQL + "            )" + Chr(13)
                SQL = SQL + " WHERE EXISTS (" + Chr(13)
                SQL = SQL + "               SELECT 1 " + Chr(13)
                SQL = SQL + "                FROM " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
                SQL = SQL + "                WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "                AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "                AND   ContPlanoSaldo.MesAno = TT.MesAno"
                SQL = SQL + "              )" + Chr(13)
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            
            '********************************************************************
            Me.Caption = UCase("AJUSTANDO DÉBITOS POR C.CUSTO : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
            SQL = SQL + " AS  " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
            SQL = SQL + MSqlStr(MesBase) + " AS MesAno , " + Chr(13)
            SQL = SQL + " L.Debite AS Redutor," + Chr(13)
            SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
            SQL = SQL + " SUM(C.Valor) AS Valor" + Chr(13)
            SQL = SQL + " FROM  ContLancamento L,ContLancamentoCCusto C  " + Chr(13)
            SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
            SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
            SQL = SQL + " AND   C.DC = " + MSqlStr("D") + Chr(13)
            SQL = SQL + " GROUP BY  L.Empresa,L.Debite,C.CCusto "
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE INDEX TotalTmp_Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,CCusto,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            If UsuarioBanco = "PG" Then
                SQL = " UPDATE ContPlanoSaldoCC A" + Chr(13)
                SQL = SQL + " SET    Debito = B.Valor" + Chr(13)
                SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + " WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + " AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + " AND   A.CCusto = B.CCusto" + Chr(13)
                SQL = SQL + " AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + " AND   EXISTS (SELECT 1" + Chr(13)
                SQL = SQL + "                FROM  " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + "                WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + "                AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + "                AND   A.CCusto = B.CCusto" + Chr(13)
                SQL = SQL + "                AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + "              )" + Chr(13)
            Else
                SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
                SQL = SQL + " Debito = (SELECT TT.Valor" + Chr(13)
                SQL = SQL + "             FROM  " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
                SQL = SQL + "             WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
                SQL = SQL + "           )" + Chr(13)
                SQL = SQL + " WHERE EXISTS (" + Chr(13)
                SQL = SQL + "               SELECT 1 " + Chr(13)
                SQL = SQL + "               FROM " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
                SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "               AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "               AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
                SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
                SQL = SQL + "             )" + Chr(13)
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            Me.Caption = UCase("AJUSTANDO CRÉDITOS POR C.CUSTO : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            
            '********************************************************************
            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
            SQL = SQL + " AS  " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
            SQL = SQL + MSqlStr(MesBase) + " AS MesAno , " + Chr(13)
            SQL = SQL + " L.Credite AS Redutor," + Chr(13)
            SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
            SQL = SQL + " SUM(C.Valor) AS Valor" + Chr(13)
            SQL = SQL + " FROM  ContLancamento L,ContLancamentoCCusto C  " + Chr(13)
            SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
            SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
            SQL = SQL + " AND   C.DC = " + MSqlStr("C") + Chr(13)
            SQL = SQL + " GROUP BY  L.Empresa,L.Credite,C.CCusto " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " CREATE INDEX TotalTmp_Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,CCusto,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            If UsuarioBanco = "PG" Then
                SQL = " UPDATE ContPlanoSaldoCC A" + Chr(13)
                SQL = SQL + " SET    Credito = B.Valor" + Chr(13)
                SQL = SQL + " FROM   " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + " WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + " AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + " AND   A.CCusto = B.CCusto" + Chr(13)
                SQL = SQL + " AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + " AND   EXISTS (SELECT 1" + Chr(13)
                SQL = SQL + "                FROM  " + "T" + UsuarioCodigo + "_TotalTmp B" + Chr(13)
                SQL = SQL + "                WHERE A.Empresa = B.Empresa" + Chr(13)
                SQL = SQL + "                AND   A.Redutor = B.Redutor" + Chr(13)
                SQL = SQL + "                AND   A.CCusto = B.CCusto" + Chr(13)
                SQL = SQL + "                AND   A.MesAno = B.MesAno" + Chr(13)
                SQL = SQL + "              )" + Chr(13)
            Else
                SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
                SQL = SQL + " Credito = (SELECT TT.Valor" + Chr(13)
                SQL = SQL + "             FROM  " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
                SQL = SQL + "             WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
                SQL = SQL + "             AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
                SQL = SQL + "            )" + Chr(13)
                SQL = SQL + " WHERE EXISTS (" + Chr(13)
                SQL = SQL + "               SELECT 1 " + Chr(13)
                SQL = SQL + "               FROM " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
                SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
                SQL = SQL + "               AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
                SQL = SQL + "               AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
                SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
                SQL = SQL + "              )" + Chr(13)
            End If
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            Me.Caption = UCase("AJUSTANDO SALDO FINAL : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = " UPDATE ContPlanoSaldo SET " + Chr(13)
            SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
            SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            Me.Caption = UCase("AJUSTANDO SALDO FINAL C.CUSTO : (" + MesBase + ")")
            LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
            '********************************************************************
            SQL = " UPDATE ContPlanoSaldoCC SET " + Chr(13)
            SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
            SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = " DELETE ContLancamentoAlterado" + Chr(13)
            SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND    Alterado = " + MSqlStr(MesBase) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************
            SQL = "SELECT COUNT(*)" + Chr(13)
            SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) = 0 Then MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgOk
            Set TblCons = Nothing
            '************************************************************************
            For A = 0 To ListaOk.ListCount - 1
                If InStr(ListaOk.List(A), Left(MesBase, 2) + "/20" + Right(MesBase, 2)) <> 0 Then
                   ListaOk.RemoveItem (A)
                   Exit For
                End If
            Next A
            '********************************************************************
            MesBase = MDataPrx(MesBase)
            '********************************************************************
     Wend
End Sub
Private Sub Ajustar()
      '**************************************************************************
      Dim MesBase As String
      '**************************************************************************
      Screen.MousePointer = vbHourglass
      '**************************************************************************
      Timex = Timer
      '**************************************************************************
      CmdAjustar.Enabled = False
      CmdNovamente.Enabled = False
      CmdCancel.Enabled = False
      CmdTexto.Enabled = False
      '**************************************************************************
      MesBase = MMAABase
      '**************************************************************************
      '**************************************************************************
      Me.Caption = UCase("EXCLUINDO CLASSIFICAÇÕES ALTERADAS")
      LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
      '**************************************************************************
      SQL = " DELETE ContPlanoSaldo " + Chr(13)
      SQL = SQL + " WHERE" + Chr(13)
      SQL = SQL + " (Empresa,Redutor,Classificacao)" + Chr(13)
      SQL = SQL + " IN (" + Chr(13)
      SQL = SQL + "     SELECT Empresa,Redutor,Classificacao FROM ContPlanoSaldo" + Chr(13)
      SQL = SQL + "     MINUS" + Chr(13)
      SQL = SQL + "     SELECT Empresa,Redutor,Classificacao FROM ContPlano" + Chr(13)
      SQL = SQL + "    )"
      AbreTabela.SqlSELECT (SQL)
      '**************************************************************************
      Me.Caption = UCase("EXCLUINDO CLASSIFICAÇÕES ALTERADAS POR C.CUSTO")
      LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
      '**************************************************************************
      SQL = " DELETE ContPlanoSaldoCC " + Chr(13)
      SQL = SQL + " WHERE" + Chr(13)
      SQL = SQL + " (Empresa,Redutor,Classificacao)" + Chr(13)
      SQL = SQL + " IN (" + Chr(13)
      SQL = SQL + "     SELECT Empresa,Redutor,Classificacao FROM ContPlanoSaldoCC" + Chr(13)
      SQL = SQL + "     MINUS" + Chr(13)
      SQL = SQL + "     SELECT Empresa,Redutor,Classificacao FROM ContPlano" + Chr(13)
      SQL = SQL + "    )"
      AbreTabela.SqlSELECT (SQL)
      '**************************************************************************
      Me.Caption = UCase("LIMPANDO TOTAIS DOS MOVIMENTOS PARA O MES " + MMAABase)
      LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
      '**************************************************************************
      SQL = " DELETE ContPlanoSaldo " + Chr(13)
      SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
      SQL = SQL + " AND   MesAno  =  " + MSqlStr(MesBase) + Chr(13)
      SQL = SQL + " AND   Redutor IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) "
      AbreTabela.SqlSELECT (SQL)
      '**************************************************************************
      Me.Caption = UCase("ZERANDO TOTAIS DOS MOVIMENTOS DOS C.CUSTOS PARA O MES " + MesBase)
      LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
      '**************************************************************************
      SQL = " DELETE ContPlanoSaldoCC " + Chr(13)
      SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
      SQL = SQL + " AND   MesAno  =  " + MSqlStr(MesBase) + Chr(13)
      SQL = SQL + " AND   Redutor IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) "
      AbreTabela.SqlSELECT (SQL)
      '**************************************************************************
      Me.Caption = UCase("ANALISANDO C.CUSTOS ATIVOS")
      LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
      '**************************************************************************
      SQL = " SELECT COUNT(*) " + Chr(13)
      SQL = SQL + " FROM (" + Chr(13)
      SQL = SQL + "       SELECT CCusto " + Chr(13)
      SQL = SQL + "       FROM ContPlanoSaldoCC" + Chr(13)
      SQL = SQL + "       WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
      SQL = SQL + "       GROUP BY CCusto" + Chr(13)
      SQL = SQL + "       UNION " + Chr(13)
      SQL = SQL + "       SELECT C.CCusto " + Chr(13)
      SQL = SQL + "       FROM ContLancamento L,ContLancamentoCCusto C" + Chr(13)
      SQL = SQL + "       WHERE L.Registro = C.Registro" + Chr(13)
      SQL = SQL + "       AND   L.Empresa  = C.Empresa" + Chr(13)
      SQL = SQL + "       AND   L.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
      SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
      SQL = SQL + "       GROUP BY C.CCusto" + Chr(13)
      SQL = SQL + "      )"
      Set TblConsCC = AbreTabela.SqlSELECT(SQL): DoEvents
      '**************************************************************************
      QtdCC = TblConsCC(0)
      Termometro.Min = 0
      Termometro.Value = 0
      Termometro.Max = QtdCC
      Termometro.Visible = False
      '**************************************************************************
      Set TblConsCC = Nothing
      '**************************************************************************
      SQL = " SELECT CCusto " + Chr(13)
      SQL = SQL + "       FROM ContPlanoSaldoCC" + Chr(13)
      SQL = SQL + "       WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
      SQL = SQL + "       GROUP BY CCusto" + Chr(13)
      SQL = SQL + "       UNION " + Chr(13)
      SQL = SQL + "       SELECT C.CCusto " + Chr(13)
      SQL = SQL + "       FROM ContLancamento L,ContLancamentoCCusto C" + Chr(13)
      SQL = SQL + "       WHERE L.Registro = C.Registro" + Chr(13)
      SQL = SQL + "       AND   L.Empresa  = C.Empresa" + Chr(13)
      SQL = SQL + "       AND   L.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
      SQL = SQL + "       AND   L.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
      SQL = SQL + "       GROUP BY C.CCusto" + Chr(13)
      Set TblConsCC = AbreTabela.SqlSELECT(SQL): DoEvents
      '**************************************************************************
      While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
        '************************************************************************
        Me.Caption = UCase("ZERANDO SALDOS NÃO MOVIMENTADO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoInicial = 0," + Chr(13)
        SQL = SQL + " Debito  = 0," + Chr(13)
        SQL = SQL + " Credito = 0," + Chr(13)
        SQL = SQL + " SaldoFinal = 0" + Chr(13)
        SQL = SQL + " WHERE (Redutor,Empresa) IN (SELECT Redutor,Empresa" + Chr(13)
        SQL = SQL + "                             FROM   ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                             WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND    MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + "                             MINUS" + Chr(13)
        SQL = SQL + "                             SELECT Redutor,Empresa" + Chr(13)
        SQL = SQL + "                             FROM   ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                             WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND    MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                             )" + Chr(13)
        SQL = SQL + " AND    MesAno = " + MSqlStr(MesBase)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("ZERANDO SALDOS POR CCUSTO NÃO MOVIMENTADO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " UPDATE ContPlanoSaldoCC SET " + Chr(13)
        SQL = SQL + " SaldoInicial = 0," + Chr(13)
        SQL = SQL + " Debito  = 0," + Chr(13)
        SQL = SQL + " Credito = 0," + Chr(13)
        SQL = SQL + " SaldoFinal = 0" + Chr(13)
        SQL = SQL + " WHERE (Redutor,Empresa,CCusto) IN (SELECT Redutor,Empresa,CCusto" + Chr(13)
        SQL = SQL + "                                    FROM   ContPlanoSaldoCC" + Chr(13)
        SQL = SQL + "                                    WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                    AND    MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + "                                    MINUS" + Chr(13)
        SQL = SQL + "                                    SELECT Redutor,Empresa,CCusto" + Chr(13)
        SQL = SQL + "                                    FROM   ContPlanoSaldoCC" + Chr(13)
        SQL = SQL + "                                    WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                    AND    MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + " AND    MesAno = " + MSqlStr(MesBase)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("ZERANDO SALDOS POR CCUSTO NÃO LANÇADOS")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " UPDATE ContPlanoSaldoCC SET " + Chr(13)
        SQL = SQL + " Debito  = 0," + Chr(13)
        SQL = SQL + " Credito = 0" + Chr(13)
        SQL = SQL + " WHERE (Redutor,Empresa,CCusto) IN (SELECT Redutor,Empresa,CCusto" + Chr(13)
        SQL = SQL + "                                    FROM   ContPlanoSaldoCC" + Chr(13)
        SQL = SQL + "                                    WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                    AND    MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + "                                    MINUS" + Chr(13)
        SQL = SQL + "                                    SELECT * FROM (" + Chr(13)
        SQL = SQL + "                                                   SELECT L.DEBITE,L.EMPRESA,C.CCUSTO" + Chr(13)
        SQL = SQL + "                                                   From" + Chr(13)
        SQL = SQL + "                                                   CONTLANCAMENTO L," + Chr(13)
        SQL = SQL + "                                                   CONTLANCAMENTOCCUSTO C" + Chr(13)
        SQL = SQL + "                                                   WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                                                   AND   L.EMPRESA  = C.EMPRESA" + Chr(13)
        SQL = SQL + "                                                   AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                   AND   L.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                                                   Union All" + Chr(13)
        SQL = SQL + "                                                   SELECT L.CREDITE,L.EMPRESA,C.CCUSTO" + Chr(13)
        SQL = SQL + "                                                   From" + Chr(13)
        SQL = SQL + "                                                   CONTLANCAMENTO L," + Chr(13)
        SQL = SQL + "                                                   CONTLANCAMENTOCCUSTO C" + Chr(13)
        SQL = SQL + "                                                   WHERE L.Registro = C.Registro" + Chr(13)
        SQL = SQL + "                                                   AND   L.EMPRESA  = C.EMPRESA" + Chr(13)
        SQL = SQL + "                                                   AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                   AND   L.Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + "                                                  )" + Chr(13)
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + " AND    MesAno = " + MSqlStr(MesBase)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("INCLUINDO CONTAS NÃO MOVIMENTADAS SALDO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " INSERT INTO ContPlanoSaldo (" + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " MesAno," + Chr(13)
        SQL = SQL + " SaldoInicial," + Chr(13)
        SQL = SQL + " Debito," + Chr(13)
        SQL = SQL + " Credito," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + MSqlStr(MesBase) + "," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar" + Chr(13)
        SQL = SQL + " FROM  ContPlanoSaldo" + Chr(13)
        SQL = SQL + " WHERE (Redutor,Empresa) IN (SELECT Redutor,Empresa" + Chr(13)
        SQL = SQL + "                             FROM   ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                             WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND    MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                             MINUS" + Chr(13)
        SQL = SQL + "                             SELECT Redutor,Empresa" + Chr(13)
        SQL = SQL + "                             FROM   ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                             WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND    MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + "                            )" + Chr(13)
        SQL = SQL + " AND    MesAno = " + MSqlStr(MDataAnt(MesBase))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("INCLUINDO CONTAS NÃO MOVIMENTADAS SALDOCC")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " INSERT INTO ContPlanoSaldoCC (" + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " CCusto," + Chr(13)
        SQL = SQL + " MesAno," + Chr(13)
        SQL = SQL + " SaldoInicial," + Chr(13)
        SQL = SQL + " Debito," + Chr(13)
        SQL = SQL + " Credito," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " CCusto," + Chr(13)
        SQL = SQL + MSqlStr(MesBase) + "," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar" + Chr(13)
        SQL = SQL + " FROM  ContPlanoSaldoCC" + Chr(13)
        SQL = SQL + " WHERE (Redutor,Empresa,CCusto) IN (SELECT Redutor,Empresa,CCusto" + Chr(13)
        SQL = SQL + "                                    FROM   ContPlanoSaldoCC" + Chr(13)
        SQL = SQL + "                                    WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                    AND    MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                                    MINUS" + Chr(13)
        SQL = SQL + "                                    SELECT Redutor,Empresa,CCusto" + Chr(13)
        SQL = SQL + "                                    FROM   ContPlanoSaldoCC" + Chr(13)
        SQL = SQL + "                                    WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                    AND    MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + "                                   )" + Chr(13)
        SQL = SQL + " AND    MesAno = " + MSqlStr(MDataAnt(MesBase))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("TRANSFERINDO SALDO INICIAIS")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldo INICIAL SET" + Chr(13)
        SQL = SQL + " INICIAL.SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
        SQL = SQL + "                             FROM  ContPlanoSaldo FINAL" + Chr(13)
        SQL = SQL + "                             WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                             AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                            ),0)" + Chr(13)
        SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(INICIAL.SaldoInicial,0) <> NVL((SELECT FINAL.SaldoFinal " + Chr(13)
        SQL = SQL + "                                           FROM  ContPlanoSaldo FINAL" + Chr(13)
        SQL = SQL + "                                           WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                                           AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                           AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                                         ),0)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("TRANSFERINDO SALDO INICIAIS CCUSTO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldoCC INICIAL SET" + Chr(13)
        SQL = SQL + " INICIAL.SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
        SQL = SQL + "                             FROM  ContPlanoSaldoCC FINAL" + Chr(13)
        SQL = SQL + "                             WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                             AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                             AND   FINAL.CCusto = INICIAL.CCusto" + Chr(13)
        SQL = SQL + "                            ),0)" + Chr(13)
        SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(INICIAL.SaldoInicial,0) <> NVL((SELECT FINAL.SaldoFinal " + Chr(13)
        SQL = SQL + "                                           FROM  ContPlanoSaldoCC FINAL" + Chr(13)
        SQL = SQL + "                                           WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                                           AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                           AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                                           AND   FINAL.CCusto = INICIAL.CCusto" + Chr(13)
        SQL = SQL + "                                         ),0)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("AJUSTANDO SALDO FINAL PARA O MES " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("AJUSTANDO SALDO FINAL PARA O MES " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
        SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("ANALISANDO CONTAS MOVIMENTADAS")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContLancamentoTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContLancamentoTmp NOLOGGING AS" + Chr(13)
        SQL = SQL + " SELECT Debite AS Redutor FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        SQL = SQL + " UNION " + Chr(13)
        SQL = SQL + " SELECT Credite AS Redutor FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MesBase), MDataUlt(MesBase)) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_ContLancamentoTmp (Redutor) COMPUTE STATISTICS NOLOGGING"
        '************************************************************************
        Termometro.Value = 0
        Termometro.Visible = False
        '************************************************************************
        Me.Caption = UCase("GERANDO REGISTROS PARA O MES " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = " INSERT INTO ContPlanoSaldo (" + Chr(13)
        SQL = SQL + " Redutor," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " MesAno," + Chr(13)
        SQL = SQL + " SaldoInicial," + Chr(13)
        SQL = SQL + " Debito," + Chr(13)
        SQL = SQL + " Credito," + Chr(13)
        SQL = SQL + " SaldoFinal," + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " Redutor, " + Chr(13)
        SQL = SQL + " Empresa, " + Chr(13)
        SQL = SQL + MSqlStr(MesBase) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)
        SQL = SQL + " Classificacao," + Chr(13)
        SQL = SQL + " Elementar " + Chr(13)
        SQL = SQL + " FROM  ContPlano" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Classificacao IN (" + Chr(13)
        SQL = SQL + "                         (" + Chr(13)
        SQL = SQL + "                          SELECT Classificacao FROM ContPlano" + Chr(13)
        SQL = SQL + "                          WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                          AND   Redutor IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContLancamentoTmp" + Chr(13)
        SQL = SQL + "                                           WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                           )" + Chr(13)
        SQL = SQL + "                          UNION" + Chr(13)
        SQL = SQL + "                          SELECT Classificacao FROM ContPlano" + Chr(13)
        SQL = SQL + "                          WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                          AND   Elementar = " + MSqlStr("B") + Chr(13)
        SQL = SQL + "                         )" + Chr(13)
        SQL = SQL + "                         MINUS " + Chr(13)
        SQL = SQL + "                         SELECT Classificacao FROM ContPlanoSaldo" + Chr(13)
        SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                         AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + "                  )"
        AbreTabela.SqlSELECT (SQL): DoEvents
        '************************************************************************
        If Not (TblConsCC.EOF) Then
          Termometro.Visible = True
          TblConsCC.MoveFirst
          While Not (TblConsCC.EOF)
                Termometro.Value = Termometro.Value + 1
                '****************************************************************
                Me.Caption = UCase("GERANDO REGISTROS PARA O MES : " + MesBase + "    C.CUSTO : " + TblConsCC("CCusto"))
                LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                '****************************************************************
                SQL = " INSERT INTO ContPlanoSaldoCC (" + Chr(13)
                SQL = SQL + " Redutor," + Chr(13)
                SQL = SQL + " Empresa," + Chr(13)
                SQL = SQL + " CCusto," + Chr(13)
                SQL = SQL + " MesAno," + Chr(13)
                SQL = SQL + " SaldoInicial," + Chr(13)
                SQL = SQL + " Debito," + Chr(13)
                SQL = SQL + " Credito," + Chr(13)
                SQL = SQL + " SaldoFinal," + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Elementar)" + Chr(13)
                SQL = SQL + " SELECT " + Chr(13)
                SQL = SQL + " Redutor, " + Chr(13)
                SQL = SQL + " Empresa, " + Chr(13)
                SQL = SQL + MSqlStr(TblConsCC("CCusto")) + ", " + Chr(13)
                SQL = SQL + MSqlStr(MesBase) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + MSqlNum(0) + ", " + Chr(13)
                SQL = SQL + " Classificacao," + Chr(13)
                SQL = SQL + " Elementar " + Chr(13)
                SQL = SQL + " FROM  ContPlano" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao IN (" + Chr(13)
                SQL = SQL + "                         (" + Chr(13)
                SQL = SQL + "                          SELECT Classificacao FROM ContPlano" + Chr(13)
                SQL = SQL + "                          WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                          AND   Redutor IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContLancamentoTmp" + Chr(13)
                SQL = SQL + "                                           WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                                           )" + Chr(13)
                SQL = SQL + "                          UNION" + Chr(13)
                SQL = SQL + "                          SELECT Classificacao FROM ContPlano" + Chr(13)
                SQL = SQL + "                          WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                          AND   Elementar = " + MSqlStr("B") + Chr(13)
                SQL = SQL + "                         )" + Chr(13)
                SQL = SQL + "                         MINUS" + Chr(13)
                SQL = SQL + "                         SELECT Classificacao FROM ContPlanoSaldoCC" + Chr(13)
                SQL = SQL + "                         WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                         AND   CCusto = " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                SQL = SQL + "                         AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + "                  )"
                AbreTabela.SqlSELECT (SQL): DoEvents
                DoEvents
                '****************************************************************
                SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
                SQL = SQL + " SaldoInicial = 0," + Chr(13)
                SQL = SQL + " Debito = 0," + Chr(13)
                SQL = SQL + " Credito = 0," + Chr(13)
                SQL = SQL + " SaldoFinal = 0" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Redutor = '00000-0'" + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************
                SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
                SQL = SQL + " SaldoInicial = 0," + Chr(13)
                SQL = SQL + " Debito = 0," + Chr(13)
                SQL = SQL + " Credito = 0," + Chr(13)
                SQL = SQL + " SaldoFinal = 0" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Redutor = '00000-0'" + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************
                TblConsCC.MoveNext
                '****************************************************************
          Wend
          TblConsCC.MoveFirst
        End If
        '************************************************************************
        MesBase = MDataPrx(MesBase)
        '************************************************************************
     Wend
     '***************************************************************************
     Termometro.Visible = False
     '***************************************************************************
     Me.Caption = UCase("ZERANDO DÉBITO E CRÉDITO DA CONTPLANOSALDO")
     LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
     '***************************************************************************
     SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
     SQL = SQL + " Debito = " + MSqlNum(0) + "," + Chr(13)
     SQL = SQL + " Credito = " + MSqlNum(0) + "," + Chr(13)
     SQL = SQL + " SaldoFinal = SaldoInicial " + Chr(13)
     SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     SQL = SQL + " AND   MesAno = " + MSqlStr(MMAABase) + Chr(13)
     SQL = SQL + " AND   Redutor IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) "
     AbreTabela.SqlSELECT (SQL)
     '***************************************************************************
     Me.Caption = UCase("ZERANDO DÉBITO E CRÉDITO DA ContPlanoSaldoCC")
     LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
     '***************************************************************************
     SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
     SQL = SQL + " Debito = " + MSqlNum(0) + "," + Chr(13)
     SQL = SQL + " Credito = " + MSqlNum(0) + "," + Chr(13)
     SQL = SQL + " SaldoFinal = SaldoInicial " + Chr(13)
     SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
     SQL = SQL + " AND   MesAno = " + MSqlStr(MMAABase) + Chr(13)
     SQL = SQL + " AND   Redutor IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) "
     AbreTabela.SqlSELECT (SQL)
     '***************************************************************************
     Me.Caption = UCase("AJUSTANDO DÉBITOS DOS LANÇAMENTOS NO MES " + Format(MDataUlt(MMAABase), "MM/YYYY"))
     LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '****************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
    SQL = SQL + " AS SELECT " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
    SQL = SQL + MSqlStr(MMAABase) + " AS MesAno , " + Chr(13)
    SQL = SQL + " Debite AS Redutor ,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE ContLancamento.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   ContLancamento.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   Debite IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) " + Chr(13)
    SQL = SQL + " GROUP BY  Empresa,Debite" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
    SQL = SQL + " Debito = (SELECT TT.Valor" + Chr(13)
    SQL = SQL + "             FROM " + Chr(13)
    SQL = SQL + "             " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
    SQL = SQL + "             WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldo.MesAno = TT.MesAno"
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (" + Chr(13)
    SQL = SQL + "              SELECT 1 " + Chr(13)
    SQL = SQL + "              FROM " + Chr(13)
    SQL = SQL + "             " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
    SQL = SQL + "             WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldo.MesAno = TT.MesAno"
    SQL = SQL + "            )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
     '***************************************************************************
     Me.Caption = UCase("AJUSTANDO CRÉDITOS DOS LANÇAMENTOS NO MES " + Format(MDataUlt(MMAABase), "MM/YYYY"))
     LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '****************************************************************************

     '***************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
    SQL = SQL + MSqlStr(MMAABase) + " AS MesAno , " + Chr(13)
    SQL = SQL + " Credite AS Redutor ,SUM(Valor) AS Valor FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE ContLancamento.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   ContLancamento.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   Credite IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) " + Chr(13)
    SQL = SQL + " GROUP BY  Empresa,Credite" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
    SQL = SQL + " Credito = (SELECT TT.Valor" + Chr(13)
    SQL = SQL + "             FROM " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
    SQL = SQL + "             WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldo.MesAno = TT.MesAno"
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (" + Chr(13)
    SQL = SQL + "               SELECT 1 " + Chr(13)
    SQL = SQL + "                FROM " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
    SQL = SQL + "                WHERE ContPlanoSaldo.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "                AND   ContPlanoSaldo.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "                AND   ContPlanoSaldo.MesAno = TT.MesAno"
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
     '***************************************************************************
     
    '****************************************************************************
     Me.Caption = UCase("AJUSTANDO DÉBITOS DOS LANÇAMENTOS NO MES " + Format(MDataUlt(MMAABase), "MM/YYYY") + " CENTRO DE CUSTO")
     LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '****************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
    SQL = SQL + MSqlStr(MMAABase) + " AS MesAno , " + Chr(13)
    SQL = SQL + " L.Debite AS Redutor," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
    SQL = SQL + " SUM(C.Valor) AS Valor" + Chr(13)
    SQL = SQL + " FROM  ContLancamento L,ContLancamentoCCusto C  " + Chr(13)
    SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   L.Debite IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) " + Chr(13)
    SQL = SQL + " AND   C.DC = " + MSqlStr("D") + Chr(13)
    SQL = SQL + " GROUP BY  L.Empresa,L.Debite,C.CCusto "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,CCusto,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
    SQL = SQL + " Debito = (SELECT TT.Valor" + Chr(13)
    SQL = SQL + "             FROM  " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
    SQL = SQL + "             WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (" + Chr(13)
    SQL = SQL + "               SELECT 1 " + Chr(13)
    SQL = SQL + "               FROM " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
    SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
    SQL = SQL + "             )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
     '***************************************************************************
     Me.Caption = UCase("AJUSTANDO CRÉDITOS DOS LANÇAMENTOS NO MES " + Format(MDataUlt(MMAABase), "MM/YYYY") + " CENTRO DE CUSTO")
     LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '****************************************************************************

     '***************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TotalTmp " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TotalTmp NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa , " + Chr(13)
    SQL = SQL + MSqlStr(MMAABase) + " AS MesAno , " + Chr(13)
    SQL = SQL + " L.Credite AS Redutor," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
    SQL = SQL + " SUM(C.Valor) AS Valor" + Chr(13)
    SQL = SQL + " FROM  ContLancamento L,ContLancamentoCCusto C  " + Chr(13)
    SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa  = C.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   L.Credite IN (SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjuste) " + Chr(13)
    SQL = SQL + " AND   C.DC = " + MSqlStr("C") + Chr(13)
    SQL = SQL + " GROUP BY  L.Empresa,L.Credite,C.CCusto " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_TotalTmp (Redutor,CCusto,MesAno,Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************
    SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
    SQL = SQL + " Credito = (SELECT TT.Valor" + Chr(13)
    SQL = SQL + "             FROM  " + "T" + UsuarioCodigo + "_TotalTmp TT" + Chr(13)
    SQL = SQL + "             WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
    SQL = SQL + "             AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (" + Chr(13)
    SQL = SQL + "               SELECT 1 " + Chr(13)
    SQL = SQL + "               FROM " + "T" + UsuarioCodigo + "_TotalTmp  TT" + Chr(13)
    SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = TT.Empresa" + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.Redutor = TT.Redutor" + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.CCusto = TT.CCusto" + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = TT.MesAno"
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
     '***************************************************************************
       
       
     
     '***************************************************************************
     MesBase = MMAABase
     '***************************************************************************
     While Not (Right(MesBase, 2) + Left(MesBase, 2) > Format(TxtDataMax, "YYMM"))
     '***************************************************************************
        '************************************************************************
        Me.Caption = UCase("BUSCANDO SALDO INICIAL PARA O MES " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldo INICIAL SET" + Chr(13)
        SQL = SQL + " SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
        SQL = SQL + "                     FROM  ContPlanoSaldo FINAL" + Chr(13)
        SQL = SQL + "                     WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                     AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                     AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                     ),0)" + Chr(13)
        SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(SaldoInicial,0) <> NVL((SELECT SaldoFinal " + Chr(13)
        SQL = SQL + "                                   FROM  ContPlanoSaldo FINAL" + Chr(13)
        SQL = SQL + "                                   WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                                   AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                   AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                                   ),0)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("AJUSTANDO SALDO FINAL PARA O MES " + MesBase)
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        If Not (TblConsCC.EOF) Then
            TblConsCC.MoveFirst
            '********************************************************************
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = QtdCC
            Termometro.Visible = True
            '********************************************************************
            While Not (TblConsCC.EOF)
                Termometro.Value = Termometro.Value + 1
                
                '****************************************************************
                Me.Caption = UCase("BUSCANDO SALDO INICIAL PARA O MES " + MesBase + "  C.CUSTO : " + TblConsCC("CCusto"))
                LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
                '****************************************************************
                SQL = "UPDATE ContPlanoSaldoCC INICIAL SET" + Chr(13)
                SQL = SQL + " INICIAL.SaldoInicial = NVL((SELECT FINAL.SaldoFinal " + Chr(13)
                SQL = SQL + "                             FROM  ContPlanoSaldoCC FINAL" + Chr(13)
                SQL = SQL + "                             WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
                SQL = SQL + "                             AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "                             AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
                SQL = SQL + "                             AND   FINAL.CCusto = " + MSqlStr(TblConsCC("CCusto")) + Chr(13)
                SQL = SQL + "                             AND   NVL(INICIAL.SaldoInicial,0) <> NVL(FINAL.SaldoFinal,0)" + Chr(13)
                SQL = SQL + "                           ),0)" + Chr(13)
                SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
                SQL = SQL + " AND   INICIAL.CCusto = " + MSqlStr(TblConsCC("CCusto"))
                AbreTabela.SqlSELECT (SQL)
                TblConsCC.MoveNext
            Wend
            TblConsCC.MoveFirst
        End If
        '************************************************************************
        Termometro.Visible = False
        '************************************************************************
        Me.Caption = UCase("TRANSFERINDO SALDO INICIAIS")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldo INICIAL SET" + Chr(13)
        SQL = SQL + " INICIAL.SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
        SQL = SQL + "                             FROM  ContPlanoSaldo FINAL" + Chr(13)
        SQL = SQL + "                             WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                             AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                            ),0)" + Chr(13)
        SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(INICIAL.SaldoInicial,0) <> NVL((SELECT FINAL.SaldoFinal " + Chr(13)
        SQL = SQL + "                                           FROM  ContPlanoSaldo FINAL" + Chr(13)
        SQL = SQL + "                                           WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                                           AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                           AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                                         ),0)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase("TRANSFERINDO SALDO INICIAIS CCUSTO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldoCC INICIAL SET" + Chr(13)
        SQL = SQL + " INICIAL.SaldoInicial = NVL((SELECT SaldoFinal " + Chr(13)
        SQL = SQL + "                             FROM  ContPlanoSaldoCC FINAL" + Chr(13)
        SQL = SQL + "                             WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                             AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                             AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                             AND   FINAL.CCusto = INICIAL.CCusto" + Chr(13)
        SQL = SQL + "                            ),0)" + Chr(13)
        SQL = SQL + " WHERE INICIAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   INICIAL.MesAno = " + MSqlStr(MesBase) + Chr(13)
        SQL = SQL + " AND   NVL(INICIAL.SaldoInicial,0) <> NVL((SELECT FINAL.SaldoFinal " + Chr(13)
        SQL = SQL + "                                           FROM  ContPlanoSaldoCC FINAL" + Chr(13)
        SQL = SQL + "                                           WHERE FINAL.Redutor = INICIAL.Redutor " + Chr(13)
        SQL = SQL + "                                           AND   FINAL.Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                           AND   FINAL.MesAno = " + MSqlStr(MDataAnt(MesBase)) + Chr(13)
        SQL = SQL + "                                           AND   FINAL.CCusto = INICIAL.CCusto" + Chr(13)
        SQL = SQL + "                                         ),0)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        Me.Caption = UCase(UCase("AJUSTANDO SALDO FINAL PARA O MES " + MesBase))
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
        SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
        '************************************************************************
        Me.Caption = UCase(UCase("AJUSTANDO SALDO FINAL PARA O MES " + MesBase + "  TODOS OS CENTRO DE CUSTOS"))
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '************************************************************************
        SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
        SQL = SQL + " SaldoFinal = NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) " + Chr(13)
        SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesBase)
        SQL = SQL + " AND   NVL(SaldoFinal,0) <> NVL(SaldoInicial,0) - NVL(Debito,0) + NVL(Credito,0) "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************
         MesBase = MDataPrx(MesBase)
        '************************************************************************
     Wend
     '***************************************************************************
     Set TblConsCC = Nothing
     '***************************************************************************
     LblLcDebito = ""
     LbSdDebito = ""
     LblLcCredito = ""
     LbSdCredito = ""
     Screen.MousePointer = 0
     '***************************************************************************
     CmdAjustar.Enabled = True
     CmdNovamente.Enabled = True
     CmdCancel.Enabled = True
     CmdTexto.Enabled = True
     '***************************************************************************
      Me.Caption = Titulo
     '***************************************************************************
     Totalizar
End Sub
Private Sub Totalizar()
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    FraCod.Enabled = False
    TxtDataMax.Enabled = False
    CmdNovamente.Enabled = False
    CmdAjustar.Enabled = False
    CmdTexto.Enabled = False
    CmdCancel.Enabled = False
    '*****************************************************************************************************************************
    ChkOpt(0).Value = 1 '                                                                                                                             'AjustarVinculos
    ChkOpt(1).Value = 1 '                                                                                                                             'AjustarCCustos
    ChkOpt(2).Value = 0 '                                                                                                                             'AjustarArredONDamento
    ChkOpt(3).Value = 0 '                                                                                                                             'AjustarClassificacao
    ChkOpt(4).Value = 0 '                                                                                                                             'AjustarCCusto
    ChkOpt(5).Value = 0 '                                                                                                                             'AjustarSaldoInicial
    ChkOpt(6).Value = 1 '                                                                                                                             'AjustarMovimentacao
    '*****************************************************************************************************************************
    LblLancamentoQtdPS.Caption = ""
    LblLancamentoPS.Caption = ""
    '*****************************************************************************************************************************
    LblLancamentoQtd.Caption = ""
    LblLancamentoQtdDif.Caption = ""
    LblLancamento.Caption = ""
    LblLancamentoQtdVinculo.Caption = ""
    LblLancamentoVinculo.Caption = ""
    LblLancamentoCCDeb.Caption = ""
    LblLancamentoCCCred.Caption = ""
    LblLcDebito.Caption = ""
    LblLcCredito.Caption = ""
    LbSdDebito.Caption = ""
    LbSdCredito.Caption = ""
    LbSdDebitoCC.Caption = ""
    LbSdCreditoCC.Caption = ""
    LbSdIni.Caption = ""
    LbSdFin.Caption = ""
    LbSdIniCC.Caption = ""
    LbSdFinCC.Caption = ""
    '*****************************************************************************************************************************
    ListaLancamento.Clear
    Lista.Clear
    '*****************************************************************************************************************************
    CmdAjustar.Enabled = False
    CmdNovamente.Enabled = False
    CmdCancel.Enabled = False
    CmdTexto.Enabled = False
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    DoEvents
    '*****************************************************************************************************************************
    Timex = Timer
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Me.Caption = UCase("EXCLUINDO SALDOS ANTERIORES")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = " SELECT MIN(Data) FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MesAnoBase = Format(TblCons(0), "YYMM")
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT MAX(Data) FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MesAnoBaseMax = Format(TblCons(0), "YYMM")
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = " DELETE ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) < " + MSqlStr(MesAnoBase) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) < " + MSqlStr(MesAnoBase) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) > " + MSqlStr(MesAnoBaseMax) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) > " + MSqlStr(MesAnoBaseMax) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Alterado,3,2)||SUBSTR(Alterado,1,2) < " + MSqlStr(MesAnoBase) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Alterado,3,2)||SUBSTR(Alterado,1,2) > " + MSqlStr(Format(Date, "YYMM")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " DELETE ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    SUBSTR(Alterado,3,2)> " + MSqlStr(Format(Date, "YY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgOk
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("AJUSTANDO LANÇAMENTO ORIGEM ZERADA")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "UPDATE ContLancamento SET " + Chr(13)
    SQL = SQL + " Origem  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   NVL(Origem,'00') = " + MSqlStr("00")
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ZERANDO SALDO CONTA 00000-0")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    ListaLancamento.Clear
    '*****************************************************************************************************************************
    Me.Caption = UCase("AJUSTANDO CLASSIFICAÇÃO CONTA  00000-0")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "UPDATE ContPlano SET " + Chr(13)
    SQL = SQL + " Classificacao = '00000000000-0'" + Chr(13)
    SQL = SQL + " WHERE Redutor = '00000-0'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
    SQL = SQL + " Classificacao = '00000000000-0'" + Chr(13)
    SQL = SQL + " WHERE Redutor = '00000-0'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
    SQL = SQL + " Classificacao = '00000000000-0'" + Chr(13)
    SQL = SQL + " WHERE Redutor = '00000-0'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   (Debite = '00000-0' OR Credite  = '00000-0')"
    Set TblConsZer = AbreTabela.SqlSELECT(SQL): DoEvents
    If TblConsZer(0) = 0 Then
        SQL = "UPDATE ContPlanoSaldo SET " + Chr(13)
        SQL = SQL + " SaldoInicial = 0," + Chr(13)
        SQL = SQL + " Debito = 0," + Chr(13)
        SQL = SQL + " Credito = 0," + Chr(13)
        SQL = SQL + " SaldoFinal = 0" + Chr(13)
        SQL = SQL + " WHERE Redutor = '00000-0'" + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MMAABase)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        Me.Caption = UCase("ZERANDO SALDO CONTA 00000-0 POR CCUSTO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = "UPDATE ContPlanoSaldoCC SET " + Chr(13)
        SQL = SQL + " SaldoInicial = 0," + Chr(13)
        SQL = SQL + " Debito = 0," + Chr(13)
        SQL = SQL + " Credito = 0," + Chr(13)
        SQL = SQL + " SaldoFinal = 0" + Chr(13)
        SQL = SQL + " WHERE Redutor = '00000-0'" + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MMAABase)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsZer = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("SELECIONANDO LANÇAMENTOS DO MES")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT Count(*) " + Chr(13)
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Debite =  Credite" + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex)))
    LblLancamentoQtdDif = TblCons(0)
    Set TblCons = Nothing
    If MVal(LblLancamentoQtdDif) <> 0 Then
        '*************************************************************************************************************************
        Me.Caption = UCase("ANALISANDO LANÇAMENTOS IRREGULARES")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = "SELECT Registro,Data,Debite,Credite,Valor" + Chr(13)
        SQL = SQL + " FROM ContLancamento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Debite =  Credite" + Chr(13)
        SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + " AND   ROWNUM <= 50"
        Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            ListaLancamento.AddItem (MCenterSt("LANÇAMENTOS CONTAS IRREGULARES", 50))
            ListaLancamento.AddItem ("")
            Ms = " REGISTRO     DATA    DEBITE CREDITE         VALOR"
            ListaLancamento.AddItem (Ms)
            ListaLancamento.AddItem (String(50, "-"))
            While Not (TblCons.EOF)
                Ms = TblCons("Registro") + " " + MFormat(TblCons("Data"), "##/##/####") + " " + TblCons("Debite") + " " + TblCons("Credite") + MFormat(TblCons("Valor"), "999999.99#,##")
                ListaLancamento.AddItem (Ms)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        ListaLancamento.AddItem ("")
        ListaLancamento.AddItem (String(50, "-"))
    End If
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO SALDOS SIMPLES")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(Valor),Count(*) "
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND  Debite <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLancamentoPS = MFormat(TblCons(0), "9999999999.99#,##")
   'LblLancamentoQtdPS = MFormat(TblCons(1), "99999999#"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT Count(*) "
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND  (" + Chr(13)
    SQL = SQL + "       Debite = " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + "       OR" + Chr(13)
    SQL = SQL + "       Credite = " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLancamentoQtdPS = MFormat(TblCons(0), "99999999#"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO SALDOS DA CONTLANÇAMENTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(Valor),Count(*) "
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Debite <> Credite" + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLancamento = MFormat(TblCons(0), "9999999999.99#,##")
    LblLancamentoQtd = MFormat(TblCons(1), "99999999#"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO SALDOS DA CONTLANÇAMENTOVINCULO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(V.Valor) "
    SQL = SQL + " FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
    SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLancamentoVinculo = MFormat(TblCons(0), "9999999999.99#,##")
    LblLancamentoQtdVinculo = MFormat(0, "99999999#"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    If MVal(LblLancamento) <> MVal(LblLancamentoVinculo) Then
        '*************************************************************************************************************************
        Me.Caption = UCase("TOTALIZANDO QUANTIDADE DA CONTLANÇAMENTO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = " SELECT COUNT(*) FROM (" + Chr(13)
        SQL = SQL + "                   (" + Chr(13)
        SQL = SQL + "                    SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                    MINUS" + Chr(13)
        SQL = SQL + "                    SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
        SQL = SQL + "                    WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                    AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                    AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                    GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + "                   UNION" + Chr(13)
        SQL = SQL + "                   (" + Chr(13)
        SQL = SQL + "                    SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
        SQL = SQL + "                    WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                    AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                    AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                    GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                    MINUS" + Chr(13)
        SQL = SQL + "                    SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                    WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                   )" + Chr(13)
        SQL = SQL + "               )"
        Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        LblLancamentoQtdVinculo = MFormat(TblCons(0), "99999999#"): DoEvents
        Set TblCons = Nothing
        '*************************************************************************************************************************
        Me.Caption = UCase("VERIFICANDO VÍNCULOS COM DIFERENÇA")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = "SELECT Empresa,Registro,Data,MAX(Lancamento) AS Lancamento,MAX(Vinculo) AS Vinculo" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "        SELECT L.Empresa AS Empresa , L.Registro AS Registro , L.Data AS Data ,L.Valor AS Lancamento ,NVL(SUM(V.Valor),0)  AS Vinculo" + Chr(13)
        SQL = SQL + "        FROM ContLancamento L,ContLancamentoVinculo V " + Chr(13)
        SQL = SQL + "        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "        AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND L.Registro IN(" + Chr(13)
        SQL = SQL + "                          SELECT Registro FROM (" + Chr(13)
        SQL = SQL + "                                                   (" + Chr(13)
        SQL = SQL + "                                                     SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                     WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                     MINUS" + Chr(13)
        SQL = SQL + "                                                     SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
        SQL = SQL + "                                                     WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                     GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                    )" + Chr(13)
        SQL = SQL + "                                                    UNION" + Chr(13)
        SQL = SQL + "                                                    (" + Chr(13)
        SQL = SQL + "                                                     SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
        SQL = SQL + "                                                     WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                     GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                     MINUS" + Chr(13)
        SQL = SQL + "                                                     SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                     WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                   )  " + Chr(13)
        SQL = SQL + "                                              ) B" + Chr(13)
        SQL = SQL + "                         WHERE  ROWNUM <= 200" + Chr(13)
        SQL = SQL + "                         )  " + Chr(13)
        SQL = SQL + "        GROUP BY  L.Empresa,L.Registro, L.Data ,L.Valor" + Chr(13)
        SQL = SQL + "        UNION " + Chr(13)
        SQL = SQL + "        SELECT L.Empresa AS Empresa , L.Registro AS Registro , L.Data AS Data ,L.Valor AS Lancamento ,0  AS Vinculo" + Chr(13)
        SQL = SQL + "        FROM ContLancamento L " + Chr(13)
        SQL = SQL + "        WHERE L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND L.Registro IN(" + Chr(13)
        SQL = SQL + "                          SELECT Registro FROM (" + Chr(13)
        SQL = SQL + "                                                   (" + Chr(13)
        SQL = SQL + "                                                     SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                     WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                     MINUS" + Chr(13)
        SQL = SQL + "                                                     SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
        SQL = SQL + "                                                     WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                     GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                    )  " + Chr(13)
        SQL = SQL + "                                                    UNION" + Chr(13)
        SQL = SQL + "                                                    (" + Chr(13)
        SQL = SQL + "                                                     SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoVinculo V" + Chr(13)
        SQL = SQL + "                                                     WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                     AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                     GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                     MINUS" + Chr(13)
        SQL = SQL + "                                                     SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                     WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                     AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                   )   " + Chr(13)
        SQL = SQL + "                                              ) B" + Chr(13)
        SQL = SQL + "                         WHERE  ROWNUM <= 200" + Chr(13)
        SQL = SQL + "                         )  " + Chr(13)
        SQL = SQL + "        GROUP BY  L.Empresa,L.Registro, L.Data,L.Valor" + Chr(13)
        SQL = SQL + "      ) D " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " GROUP BY Empresa,Registro,Data"
        SQL = SQL + " ORDER BY Empresa,Data,Registro"
        Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            ListaLancamento.AddItem (MCenterSt("VÍNCULOS COM DIFERENÇAS", 50))
            ListaLancamento.AddItem ("")
            Ms = " REGISTRO     DATA       LANÇAMENTO       VINCULO"
            ListaLancamento.AddItem (Ms)
            ListaLancamento.AddItem (String(50, "-"))
            While Not (TblCons.EOF)
                Ms = TblCons("Registro") + " " + MFormat(TblCons("Data"), "##/##/####") + MFormat(TblCons("Lancamento"), "9999999.99#,##") + MFormat(TblCons("Vinculo"), "9999999.99#,##")
                ListaLancamento.AddItem (Ms)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO SALDOS DA CONTLANÇAMENTOCCUSTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(V.Valor) "
    SQL = SQL + " FROM ContLancamento L,ContLancamentoCcusto V" + Chr(13)
    SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   V.DC = " + MSqlStr("D")
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLancamentoCCDeb = MFormat(TblCons(0), "9999999999.99#,##")
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    If MVal(LblLancamento) <> MVal(LblLancamentoCCDeb) Then
        '*************************************************************************************************************************
        Me.Caption = UCase("TOTALIZANDO QUANTIDADE DÉBITO POR CCUSTO")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        Me.Caption = UCase("VERIFICANDO CCUSTO COM DIFERENÇA")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = " SELECT Registro,Data,MAX(Lancamento) AS Lancamento,MAX(Vinculo) AS Vinculo" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "           SELECT L.Registro AS Registro , L.Data AS Data ,L.Valor AS Lancamento , NVL(SUM(V.Valor),0)  AS Vinculo" + Chr(13)
        SQL = SQL + "           FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "           WHERE L.Registro = V.Registro " + Chr(13)
        SQL = SQL + "           AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "           AND L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "           AND L.Debite  <> " + MSqlStr("00000-0") + Chr(13)
        SQL = SQL + "           AND L.Registro IN(" + Chr(13)
        SQL = SQL + "                             SELECT Registro FROM (" + Chr(13)
        SQL = SQL + "                                                      (" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("D") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                       ) " + Chr(13)
        SQL = SQL + "                                                       UNION" + Chr(13)
        SQL = SQL + "                                                       (" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("D") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                       AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                      ) " + Chr(13)
        SQL = SQL + "                                                 ) AB" + Chr(13)
        SQL = SQL + "                            WHERE  ROWNUM <= 200" + Chr(13)
        SQL = SQL + "                            )   " + Chr(13)
        SQL = SQL + "           GROUP BY  L.Registro, L.Data ,L.Valor" + Chr(13)
        SQL = SQL + "           UNION " + Chr(13)
        SQL = SQL + "           SELECT L.Registro AS Registro , L.Data AS Data ,L.Valor AS Lancamento , 0  AS Vinculo" + Chr(13)
        SQL = SQL + "           FROM ContLancamento L" + Chr(13)
        SQL = SQL + "           WHERE L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "           AND L.Debite  <> " + MSqlStr("00000-0") + Chr(13)
        SQL = SQL + "           AND L.Registro IN(" + Chr(13)
        SQL = SQL + "                             SELECT Registro FROM (" + Chr(13)
        SQL = SQL + "                                                      (" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("D") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                       ) " + Chr(13)
        SQL = SQL + "                                                       UNION" + Chr(13)
        SQL = SQL + "                                                       (" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("D") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                       AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                      ) " + Chr(13)
        SQL = SQL + "                                                 ) AD" + Chr(13)
        SQL = SQL + "                            WHERE  ROWNUM <= 200" + Chr(13)
        SQL = SQL + "                            ) " + Chr(13)
        SQL = SQL + "           GROUP BY  L.Registro, L.Data ,L.Valor" + Chr(13)
        SQL = SQL + "         ) AF" + Chr(13)
        If UsuarioBanco <> "PG" Then
            SQL = SQL + " WHERE ROWNUM <= 200" + Chr(13)
        End If
        SQL = SQL + " GROUP BY Registro,Data" + Chr(13)
        SQL = SQL + " ORDER BY Data,Registro"
        Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            ListaLancamento.AddItem (String(50, "-"))
            ListaLancamento.AddItem (MCenterSt("C.CUSTO DÉBITO COM DIFERENÇAS", 50))
            ListaLancamento.AddItem ("")
            Ms = " REGISTRO     DATA       LANÇAMENTO       C.CUSTO"
            ListaLancamento.AddItem (Ms)
            ListaLancamento.AddItem (String(50, "-"))
            While Not (TblCons.EOF)
                Ms = TblCons("Registro") + " " + MFormat(TblCons("Data"), "##/##/####") + MFormat(TblCons("Lancamento"), "9999999.99#,##") + MFormat(TblCons("Vinculo"), "9999999.99#,##")
                ListaLancamento.AddItem (Ms)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = UCase("VERIFICANDO CRÉDITO POR CCUSTO COM DIFERENÇA")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(V.Valor) "
    SQL = SQL + " FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
    SQL = SQL + " WHERE L.Registro = V.Registro" + Chr(13)
    SQL = SQL + " AND   L.Empresa = V.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   V.DC = " + MSqlStr("C")
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLancamentoCCCred = MFormat(TblCons(0), "9999999999.99#,##")
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    If MVal(LblLancamento) <> MVal(LblLancamentoCCCred) Then
        '*************************************************************************************************************************
        Me.Caption = UCase("VERIFICANDO CCUSTO COM DIFERENÇA")
        LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
        '*************************************************************************************************************************
        SQL = " SELECT Registro,Data,MAX(Lancamento) AS Lancamento,MAX(Vinculo) AS Vinculo" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "           SELECT L.Registro AS Registro , L.Data AS Data ,L.Valor AS Lancamento , NVL(SUM(V.Valor),0)  AS Vinculo" + Chr(13)
        SQL = SQL + "           FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "           WHERE L.Registro = V.Registro " + Chr(13)
        SQL = SQL + "           AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "           AND L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "           AND L.Credite  <> " + MSqlStr("00000-0") + Chr(13)
        SQL = SQL + "           AND L.Registro IN(" + Chr(13)
        SQL = SQL + "                             SELECT Registro FROM (" + Chr(13)
        SQL = SQL + "                                                      (" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("C") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                       ) " + Chr(13)
        SQL = SQL + "                                                       UNION" + Chr(13)
        SQL = SQL + "                                                       (" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("C") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                       AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                      ) " + Chr(13)
        SQL = SQL + "                                                 ) AB" + Chr(13)
        SQL = SQL + "                            WHERE  ROWNUM <= 200" + Chr(13)
        SQL = SQL + "                            )   " + Chr(13)
        SQL = SQL + "           GROUP BY  L.Registro, L.Data ,L.Valor" + Chr(13)
        SQL = SQL + "           UNION " + Chr(13)
        SQL = SQL + "           SELECT L.Registro AS Registro , L.Data AS Data ,L.Valor AS Lancamento , 0  AS Vinculo" + Chr(13)
        SQL = SQL + "           FROM ContLancamento L" + Chr(13)
        SQL = SQL + "           WHERE L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "           AND L.Credite  <> " + MSqlStr("00000-0") + Chr(13)
        SQL = SQL + "           AND L.Registro IN(" + Chr(13)
        SQL = SQL + "                             SELECT Registro FROM (" + Chr(13)
        SQL = SQL + "                                                      (" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("C") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                       ) " + Chr(13)
        SQL = SQL + "                                                       UNION" + Chr(13)
        SQL = SQL + "                                                       (" + Chr(13)
        SQL = SQL + "                                                        SELECT V.Registro,SUM(V.Valor)  FROM ContLancamento L,ContLancamentoCCusto V" + Chr(13)
        SQL = SQL + "                                                        WHERE L.Registro = V.Registro" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + "                                                        AND   L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                        AND   L.Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                        AND   V.DC = " + MSqlStr("C") + Chr(13)
        SQL = SQL + "                                                        GROUP BY V.Registro" + Chr(13)
        SQL = SQL + "                                                        MINUS" + Chr(13)
        SQL = SQL + "                                                        SELECT Registro,Valor FROM ContLancamento" + Chr(13)
        SQL = SQL + "                                                        WHERE  Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                       AND    Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
        SQL = SQL + "                                                      ) " + Chr(13)
        SQL = SQL + "                                                 ) AD" + Chr(13)
        SQL = SQL + "                            WHERE  ROWNUM <= 200" + Chr(13)
        SQL = SQL + "                            ) " + Chr(13)
        SQL = SQL + "           GROUP BY  L.Registro, L.Data ,L.Valor" + Chr(13)
        SQL = SQL + "         ) AF" + Chr(13)
        If UsuarioBanco <> "PG" Then
            SQL = SQL + " WHERE ROWNUM <= 200" + Chr(13)
        End If
        SQL = SQL + " GROUP BY Registro,Data" + Chr(13)
        SQL = SQL + " ORDER BY Data,Registro"
        Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            ListaLancamento.AddItem (String(50, "-"))
            ListaLancamento.AddItem (MCenterSt("C.CUSTO CRÉDITO COM DIFERENÇAS", 50))
            ListaLancamento.AddItem ("")
            Ms = " REGISTRO     DATA       LANÇAMENTO       C.CUSTO"
            ListaLancamento.AddItem (Ms)
            ListaLancamento.AddItem (String(50, "-"))
            While Not (TblCons.EOF)
                Ms = TblCons("Registro") + " " + MFormat(TblCons("Data"), "##/##/####") + MFormat(TblCons("Lancamento"), "9999999.99#,##") + MFormat(TblCons("Vinculo"), "9999999.99#,##")
                ListaLancamento.AddItem (Ms)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    '*****************************************************************************************************************************
    Me.Caption = UCase("")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    Me.Caption = UCase("VERIFICANDO CRÉDITO/DEBITO 00000-0")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = " SELECT Registro," + Chr(13)
    SQL = SQL + "  Data," + Chr(13)
    SQL = SQL + "  Debite," + Chr(13)
    SQL = SQL + "  Credite," + Chr(13)
    SQL = SQL + "  Historico," + Chr(13)
    SQL = SQL + "  Origem," + Chr(13)
    SQL = SQL + "  Valor" + Chr(13)
    SQL = SQL + " FROM CONTLANCAMENTO" + Chr(13)
    SQL = SQL + " WHERE (Debite = '00000-0' OR Credite = '00000-0')" + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Data BETWEEN " + MSqlDat(MDataPri(TxtDataMin)) + " AND " + MSqlDat(MDataUlt(TxtDataMax)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Arq = PastaLinner + "CONTABIL_INCONSISTENCIA.TXT"
        On Error Resume Next
        Kill Arq
        On Error GoTo 0
        Open Arq For Output As #1
        Print #1, "---------------------------"
        Print #1, "INCONSISTÊNCIAS ENCONTRADAS"
        Print #1, "---------------------------"
        Print #1,
        Print #1, "Registro   Data       Debite   Credite   Historico                                         Empresa Origem   Valor     "
        Print #1, "----------------------------------------------------------------------------------------------------------------------"
        While Not (TblCons.EOF)
            Print #1, Left(TblCons("Registro") + Space(11), 11);
            Print #1, Left(Trim(PFormat(TblCons("Data"), "##/##/####")) + Space(11), 11);
            Print #1, Left(TblCons("Debite") + Space(9), 9);
            Print #1, Left(TblCons("Credite") + Space(10), 10);
            Print #1, Left(TblCons("Historico") + Space(50), 50);
            Print #1, Left(TblCons("Origem") + Space(17), 17);
            Print #1, Left(Trim(PFormat(TblCons("Valor"), "9999999999999#,##")) + Space(10), 10)
            TblCons.MoveNext
        Wend
        Print #1,
        Print #1, "----------------------------------------------------------------------------------------------------------------------"
        Print #1, "É NECESSARIO REVISAR OS LANÇAMENTOS, CASO OS MESMOS ESTEJAM CORRETOS IGNORAR ESTE AVISO."
        Print #1, "----------------------------------------------------------------------------------------------------------------------"
        Close
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    Me.Caption = UCase("VERIFICANDO MESES COM ALTERAÇÃO DE LANÇAMENTOS")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = " SELECT INSTR(Fantasia,'MIALICH') FROM cadempresa WHERE codigo = '01'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MialickOk = TblCons(0)
    Set TblCons = Nothing
    '*****************************************************************************************************************************
If MialickOk = 0 Then
    SQL = " INSERT INTO ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " SELECT DISTINCT L.Empresa,TO_CHAR(L.Data,'MMRR')" + Chr(13)
    SQL = SQL + " FROM ContLancamento L," + Chr(13)
    SQL = SQL + "      ContLancamentoCCusto C" + Chr(13)
    SQL = SQL + " WHERE L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   C.CCusto = '00000'" + Chr(13)
    '*****************************************************************************************************************************
    SQL = " SELECT DISTINCT GrupoGeral FROM ContPlano ORDER BY GrupoGeral"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*****************************************************************************************************************************
            Me.Caption = UCase("VERIFICANDO MESES COM ALTERAÇÃO DE LANÇAMENTOS-GRUPO : " + TblCons("GrupoGeral"))
            '*****************************************************************************************************************************
            SQL = " INSERT INTO ContLancamentoAlterado" + Chr(13)
            SQL = SQL + " SELECT DISTINCT Empresa,MesAno" + Chr(13)
            SQL = SQL + " FROM   (" + Chr(13)
            SQL = SQL + "         SELECT" + Chr(13)
            SQL = SQL + "         Redutor," + Chr(13)
            SQL = SQL + "         Empresa," + Chr(13)
            SQL = SQL + "         MesAno," + Chr(13)
            SQL = SQL + "         Classificacao," + Chr(13)
            SQL = SQL + "         Elementar," + Chr(13)
            SQL = SQL + "         SUM (SaldoInicial) AS SaldoInicial," + Chr(13)
            SQL = SQL + "         SUM (Debito) AS Debito," + Chr(13)
            SQL = SQL + "         SUM (Credito) AS Credito," + Chr(13)
            SQL = SQL + "         SUM (SaldoFinal) AS SaldoFinal," + Chr(13)
            SQL = SQL + "         SUM (SaldoInicialCc) AS SaldoInicialCc," + Chr(13)
            SQL = SQL + "         SUM (DebitoCc) AS DebitoCc," + Chr(13)
            SQL = SQL + "         SUM (CreditoCc) AS CreditoCc," + Chr(13)
            SQL = SQL + "         SUM (SaldoFinalCc) AS SaldoFinalCc" + Chr(13)
            SQL = SQL + "         FROM   (" + Chr(13)
            SQL = SQL + "                 SELECT" + Chr(13)
            SQL = SQL + "                 Redutor," + Chr(13)
            SQL = SQL + "                 Empresa," + Chr(13)
            SQL = SQL + "                 MesAno," + Chr(13)
            SQL = SQL + "                 Classificacao," + Chr(13)
            SQL = SQL + "                 Elementar," + Chr(13)
            SQL = SQL + "                 SaldoInicial," + Chr(13)
            SQL = SQL + "                 Debito," + Chr(13)
            SQL = SQL + "                 Credito," + Chr(13)
            SQL = SQL + "                 SaldoFinal," + Chr(13)
            SQL = SQL + "                 0 AS SaldoInicialCc," + Chr(13)
            SQL = SQL + "                 0 AS DebitoCc," + Chr(13)
            SQL = SQL + "                 0 AS CreditoCc," + Chr(13)
            SQL = SQL + "                 0 AS SaldoFinalCc" + Chr(13)
            SQL = SQL + "                 FROM   ContPlanoSaldo" + Chr(13)
            SQL = SQL + "                 WHERE  Redutor <> '00000-0' " + Chr(13)
            SQL = SQL + "                 AND    SUBSTR(Classificacao,1,1) = " + MSqlStr(TblCons("GrupoGeral")) + Chr(13)
            '------------------------------------------------------------------------------------------------------------
            ' PROCESSO 254348
            '------------------------------------------------------------------------------------------------------------
            SQL = SQL + "                 AND    SUBSTR(MesAno,3,2) = " + MSqlStr(Right(TxtDataMax, 2)) + Chr(13)
            SQL = SQL + "                 UNION" + Chr(13)
            SQL = SQL + "                 SELECT" + Chr(13)
            SQL = SQL + "                 Redutor," + Chr(13)
            SQL = SQL + "                 Empresa," + Chr(13)
            SQL = SQL + "                 MesAno," + Chr(13)
            SQL = SQL + "                 Classificacao," + Chr(13)
            SQL = SQL + "                 Elementar," + Chr(13)
            SQL = SQL + "                 0 AS SaldoInicial," + Chr(13)
            SQL = SQL + "                 0 AS Debito," + Chr(13)
            SQL = SQL + "                 0 AS Credito," + Chr(13)
            SQL = SQL + "                 0 AS SaldoFinal," + Chr(13)
            SQL = SQL + "                 SUM (SaldoInicial) AS SaldoInicialCc," + Chr(13)
            SQL = SQL + "                 SUM (Debito) AS DebitoCc," + Chr(13)
            SQL = SQL + "                 SUM (Credito) AS CreditoCc," + Chr(13)
            SQL = SQL + "                 SUM (SaldoFinal) AS SaldoFinalCc" + Chr(13)
            SQL = SQL + "                 FROM   ContPlanoSaldoCC" + Chr(13)
            SQL = SQL + "                 WHERE  Redutor <> '00000-0' " + Chr(13)
            SQL = SQL + "                 AND    SUBSTR(Classificacao,1,1) = " + MSqlStr(TblCons("GrupoGeral")) + Chr(13)
            SQL = SQL + "                 AND    SUBSTR(MesAno,3,2) = " + MSqlStr(Right(TxtDataMax, 2)) + Chr(13)
            SQL = SQL + "                 GROUP BY" + Chr(13)
            SQL = SQL + "                         Redutor," + Chr(13)
            SQL = SQL + "                         Empresa," + Chr(13)
            SQL = SQL + "                         MesAno," + Chr(13)
            SQL = SQL + "                         Classificacao," + Chr(13)
            SQL = SQL + "                         Elementar" + Chr(13)
            SQL = SQL + "                ) A" + Chr(13)
            SQL = SQL + "         GROUP BY" + Chr(13)
            SQL = SQL + "                 Redutor," + Chr(13)
            SQL = SQL + "                 Empresa," + Chr(13)
            SQL = SQL + "                 MesAno," + Chr(13)
            SQL = SQL + "                 Classificacao," + Chr(13)
            SQL = SQL + "                 Elementar" + Chr(13)
            SQL = SQL + "         ) B" + Chr(13)
            SQL = SQL + " WHERE SaldoInicial<>SaldoInicialCc" + Chr(13)
            SQL = SQL + " OR Debito<>DebitoCc" + Chr(13)
            SQL = SQL + " OR Credito<>CreditoCc" + Chr(13)
            SQL = SQL + " OR SaldoFinal<>SaldoFinalCc" + Chr(13)
            SQL = SQL + " MINUS" + Chr(13)
            SQL = SQL + " SELECT Empresa,Alterado" + Chr(13)
            SQL = SQL + " FROM   ContLancamentoAlterado" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End If
'*****************************************************************************************************************************
    '*****************************************************************************************************************************
    SQL = "SELECT Alterado" + Chr(13)
    SQL = SQL + " FROM  ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " GROUP BY Alterado" + Chr(13)
    SQL = SQL + " ORDER BY SUBSTR(Alterado,3,2),SUBSTR(Alterado,1,2)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaOk.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaOk.AddItem ("   " + Left(TblCons("Alterado"), 2) + "/20" + Right(TblCons("Alterado"), 2))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO CRÉDITOS DA CONTLANÇAMENTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(Valor) FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   Debite <> '00000-0'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLcDebito = MFormat(TblCons(0), "9999999999.99#,##"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO CRÉDITOS DE C.CUSTO DA CONTLANÇAMENTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(Valor) FROM ContLancamento " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   Credite <> '00000-0'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LblLcCredito = MFormat(TblCons(0), "9999999999.99#,##"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO DÉBITOS DA CONTLANÇAMENTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(SaldoInicial),SUM(SaldoFinal)" + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MMAABase) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LbSdIni = MFormat(TblCons(0), "9999999999.99#,##")
    LbSdFin = MFormat(TblCons(1), "9999999999.99#,##"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    SQL = "SELECT SUM(Debito),SUM(Credito)" + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + " AND   Redutor <> " + MSqlStr("00000-0") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LbSdDebito = MFormat(TblCons(0), "9999999999.99#,##")
    LbSdCredito = MFormat(TblCons(1), "9999999999.99#,##")
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("TOTALIZANDO DÉBITOS DE C.CUSTO DA CONTLANÇAMENTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = " SELECT SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal)" + Chr(13)
    SQL = SQL + " FROM ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MMAABase) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    LbSdIniCC = MFormat(TblCons(0), "9999999999.99#,##")
    LbSdDebitoCC = MFormat(TblCons(1), "9999999999.99#,##")
    LbSdCreditoCC = MFormat(TblCons(2), "9999999999.99#,##")
    LbSdFinCC = MFormat(TblCons(3), "9999999999.99#,##"): DoEvents
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    Me.Caption = UCase("LIMPANDO A TABELA ContAjusteTMP")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContAjuste"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContAjusteTmp"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ANALISANDO SALDOS -  CONTLANCAMENTO X CONTPLANOSALDO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContAjusteTmp " + Chr(13)
    SQL = SQL + "AS" + Chr(13)
    SQL = SQL + "(" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      SELECT Redutor" + Chr(13)
    SQL = SQL + "      FROM" + Chr(13)
    SQL = SQL + "      (" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debite) As Debite,SUM(Credite) As Credite" + Chr(13)
    SQL = SQL + "             FROM" + Chr(13)
    SQL = SQL + "             (" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT Debite As Redutor,NVL(SUM(Valor),0) As Debite,0 As Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Debite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             UNION ALL" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT Credite As Redutor,0 As Debite,NVL(SUM(Valor),0) As Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Credite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             ) A" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "         MINUS" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debito) As Debite,SUM(Credito) As Credite" + Chr(13)
    SQL = SQL + "             FROM  ContPlanoSaldo" + Chr(13)
    SQL = SQL + "             WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "             AND   (Debito  <> 0 OR Credito <> 0)" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      ) B" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + ")" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ANALISANDO SALDOS -  CONTPLANOSALDO   X  CONTLANCAMENTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContAjusteTmp " + Chr(13)
    SQL = SQL + "(" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      SELECT Redutor" + Chr(13)
    SQL = SQL + "      FROM" + Chr(13)
    SQL = SQL + "      (" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debito) AS Debite,SUM(Credito) AS Credite" + Chr(13)
    SQL = SQL + "             FROM  ContPlanoSaldo" + Chr(13)
    SQL = SQL + "             WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "             AND   (Debito  <> 0 OR Credito <> 0)" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "         MINUS" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debite) As Debite,SUM(Credite) As Credite" + Chr(13)
    SQL = SQL + "             FROM" + Chr(13)
    SQL = SQL + "             (" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT" + Chr(13)
    SQL = SQL + "                        Debite AS Redutor,NVL(SUM(Valor),0) AS Debite,0 AS Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Debite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             UNION ALL" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT" + Chr(13)
    SQL = SQL + "                        Credite AS Redutor,0 AS Debite,NVL(SUM(Valor),0) AS Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Credite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             ) A" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      ) B" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + ")" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ANALISANDO SALDOS -  CONTLANCAMENTO X CONTPLANOSALDOCC")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContAjusteTmp " + Chr(13)
    SQL = SQL + "(" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      SELECT Redutor" + Chr(13)
    SQL = SQL + "      FROM" + Chr(13)
    SQL = SQL + "      (" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debite) As Debite,SUM(Credite) As Credite" + Chr(13)
    SQL = SQL + "             FROM" + Chr(13)
    SQL = SQL + "             (" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT" + Chr(13)
    SQL = SQL + "                        Debite AS Redutor,NVL(SUM(Valor),0) AS Debite,0 AS Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Debite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             UNION ALL" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT" + Chr(13)
    SQL = SQL + "                        Credite AS Redutor,0 AS Debite,NVL(SUM(Valor),0) AS Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Credite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             ) A" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "         MINUS" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debito) AS Debite,SUM(Credito) AS Credite" + Chr(13)
    SQL = SQL + "             FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "             WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "             AND   (Debito  <> 0 OR Credito <> 0)" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      ) B" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + ")" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ANALISANDO SALDOS -  CONTPLANOSALDOCC   X  CONTLANCAMENTO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContAjusteTmp " + Chr(13)
    SQL = SQL + "(" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      SELECT Redutor" + Chr(13)
    SQL = SQL + "      FROM" + Chr(13)
    SQL = SQL + "      (" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debito) AS Debite,SUM(Credito) AS Credite" + Chr(13)
    SQL = SQL + "             FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "             WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "             AND   (Debito  <> 0 OR Credito <> 0)" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "         MINUS" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "             SELECT Redutor,SUM(Debite) As Debite,SUM(Credite) As Credite" + Chr(13)
    SQL = SQL + "             FROM" + Chr(13)
    SQL = SQL + "             (" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT" + Chr(13)
    SQL = SQL + "                        Debite AS Redutor,NVL(SUM(Valor),0) AS Debite,0 AS Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Debite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             UNION ALL" + Chr(13)
    SQL = SQL + "                       (" + Chr(13)
    SQL = SQL + "                        SELECT" + Chr(13)
    SQL = SQL + "                        Credite AS Redutor,0 AS Debite,NVL(SUM(Valor),0) AS Credite" + Chr(13)
    SQL = SQL + "                        FROM  ContLancamento" + Chr(13)
    SQL = SQL + "                        WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + "                        GROUP BY Credite" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + "             ) A" + Chr(13)
    SQL = SQL + "             GROUP BY Redutor" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "      ) B" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + ")" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ANALISANDO SALDOS -  CONTPLANOSALDO   X  CONTPLANOSALDOCC")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContAjusteTmp " + Chr(13)
    SQL = SQL + "(" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "    SELECT Redutor " + Chr(13)
    SQL = SQL + "    FROM " + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "    (" + Chr(13)
    SQL = SQL + "         (" + Chr(13)
    SQL = SQL + "         SELECT Redutor,SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal)" + Chr(13)
    SQL = SQL + "         FROM  ContPlanoSaldo" + Chr(13)
    SQL = SQL + "         WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "         GROUP BY Redutor" + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "    MINUS " + Chr(13)
    SQL = SQL + "        (" + Chr(13)
    SQL = SQL + "         SELECT Redutor,SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal)" + Chr(13)
    SQL = SQL + "         FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "         WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "         GROUP BY Redutor" + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "    ) A" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + ")" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ANALISANDO SALDOS -  CONTPLANOSALDOCC   X  CONTPLANOSALDO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "INSERT INTO " + "T" + UsuarioCodigo + "_ContAjusteTmp " + Chr(13)
    SQL = SQL + "(" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "    SELECT Redutor " + Chr(13)
    SQL = SQL + "    FROM " + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + "    (" + Chr(13)
    SQL = SQL + "         (" + Chr(13)
    SQL = SQL + "         SELECT Redutor,SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal)" + Chr(13)
    SQL = SQL + "         FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "         WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "         GROUP BY Redutor" + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "    MINUS " + Chr(13)
    SQL = SQL + "        (" + Chr(13)
    SQL = SQL + "         SELECT Redutor,SUM(SaldoInicial),SUM(Debito),SUM(Credito),SUM(SaldoFinal)" + Chr(13)
    SQL = SQL + "         FROM  ContPlanoSaldo" + Chr(13)
    SQL = SQL + "         WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "         AND   MesAno  = " + MSqlStr(MMAABase) + Chr(13)
    SQL = SQL + "         GROUP BY Redutor" + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    SQL = SQL + "    ) A" + Chr(13)
    '*****************************************************************************************************************************
    SQL = SQL + ")" + Chr(13)
    '*****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_ContAjusteTmp (Redutor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = UCase("ANALISANDO SALDOS -  AGRUPANDO")
    LblTimer = Trim(MHorHrs(Int(Timer - Timex))): DoEvents
    '*****************************************************************************************************************************
    SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_ContAjuste " + Chr(13)
    SQL = SQL + "AS" + Chr(13)
    SQL = SQL + "SELECT Redutor FROM " + "T" + UsuarioCodigo + "_ContAjusteTmp " + Chr(13)
    SQL = SQL + "GROUP BY REDUTOR"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE INDEX Redutor ON " + "T" + UsuarioCodigo + "_ContAjuste (Redutor) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Lista.Clear
    SQL = "SELECT P.Redutor AS Redutor,P.Descricao" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContAjuste T,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE T.Redutor = P.Redutor" + Chr(13)
    SQL = SQL + " AND P.Redutor <> " + MSqlStr("00000-0") + Chr(13)
    SQL = SQL + " AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY P.Descricao,P.Redutor"
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Lista.AddItem (TblCons("Redutor") + "-" + MNull(TblCons("Descricao")))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If Transfer = "MENU" Then
        Transfer = ""
    End If
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
    If AjustarCCZeroOk = True Then Exit Sub
    If AjustarOk = True Then Exit Sub
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    CmdNovamente.Enabled = True
    CmdAjustar.Enabled = True
    CmdTexto.Enabled = True
    CmdCancel.Enabled = True
    FraCod.Enabled = True
    TxtDataMax.Enabled = True
    '*****************************************************************************************************************************
    ListaOk.SetFocus
End Sub


Private Sub CmdTexto_Click()
    CmdNovamente.Enabled = False
    CmdAjustar.Enabled = False
    CmdTexto.Enabled = False
    CmdCancel.Enabled = False
    '****************************************************************************
    Arq = "C:\Linner\Video.Txt"
    '****************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************
    Open Arq For Output As #1
    Print #1, String(50, "*")
    If ListaOk.ListCount <> 0 Then
       Print #1, MCenterSt(LblListaOk, 50)
        Print #1, String(50, "-")
        For A = 0 To ListaOk.ListCount - 1
            Print #1, ListaOk.List(A)
        Next A
        Print #1, String(50, "*")
        Print #1,
        Print #1,
    End If
    If Lista.ListCount <> 0 Then
        Print #1, MCenterSt(LblLista, 50)
        Print #1, String(50, "-")
        For A = 0 To Lista.ListCount - 1
            Print #1, Lista.List(A)
        Next A
        Print #1, String(50, "*")
    End If
    Print #1, "                   QTD.DIF.       LANÇAMENTOS"
    Print #1, String(50, "-")

    Print #1, "Lançamentos     : " + LblLancamentoQtd + " " + LblLancamento
    Print #1, "Vínculos        : " + LblLancamentoQtdVinculo + " " + LblLancamentoVinculo
    Print #1, "C.Custo Débito  : " + "         " + " " + LblLancamentoCCDeb
    Print #1, "C.Custo Crédito : " + "         " + " " + LblLancamentoCCCred
    Print #1, String(50, "-")
    Print #1,
    Print #1,
    Print #1, String(50, "*")
    Print #1, MCenterSt(LblListaLancamento, 50)
    Print #1, String(50, "-")
    For A = 0 To ListaLancamento.ListCount - 1
        Print #1, ListaLancamento.List(A)
    Next A
    Print #1, String(50, "*")
    Close
    '****************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
    '****************************************************************************
    CmdNovamente.Enabled = True
    CmdAjustar.Enabled = True
    CmdTexto.Enabled = True
    CmdCancel.Enabled = True
    '****************************************************************************
End Sub
Private Sub AjustarRegContabil()
    SQL = "SELECT Registro,Sequencial " + Chr(13)
    SQL = SQL + " FROM  ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(MDataPri(MMAABase), MDataUlt(MMAABase)) + Chr(13)
    SQL = SQL + " AND   Sistema = " + MSqlStr("GEMS")
    SQL = SQL + " ORDER BY Registro" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL): DoEvents
    '****************************************************************************
    While Not (TblCons.EOF)
        SQL = "UPDATE EstGems SET RegContabil  = " + MSqlStr(TblCons("Registro")) + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " Registro = " + MSqlStr(TblCons("Sequencial")) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Me.Caption = UCase(TblCons("Registro"))
        DoEvents
        TblCons.MoveNext
    Wend
    '****************************************************************************
    Set TblCons = Nothing
    End
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************
    If UsuarioBanco = "PG" Then
       SQL = "ALTER TABLE Contlancamento ENABLE TRIGGER TRG_500"
    Else
       SQL = " ALTER TRIGGER TRG_500 ENABLE" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************
    If UsuarioBanco = "PG" Then
       SQL = "ALTER TABLE ContlancamentoCCusto ENABLE TRIGGER TRG_501"
    Else
       SQL = " ALTER TRIGGER TRG_501 ENABLE" + Chr(13)
    End If
    '****************************************************************************
End Sub
