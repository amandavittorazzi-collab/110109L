VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmGridCapProcessoBI 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta do BI"
   ClientHeight    =   6405
   ClientLeft      =   45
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
   Icon            =   "FrmGridCapProcessoBI.frx":0000
   LinkTopic       =   "Form7"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraFavorito 
      Height          =   1005
      Left            =   10230
      TabIndex        =   8
      Top             =   1050
      Width           =   11265
      _Version        =   65536
      _ExtentX        =   19870
      _ExtentY        =   1764
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.ListBox ListaFavorito 
         BeginProperty Font 
            Name            =   "Courier"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5520
         Left            =   90
         Sorted          =   -1  'True
         TabIndex        =   10
         ToolTipText     =   "[Esc] Sair                [Duplo Click] Selecionar          [Delete] Excluir dos Favoritos"
         Top             =   540
         Width           =   11250
      End
      Begin Threed.SSFrame FraFavoritoGravar 
         Height          =   1815
         Left            =   2490
         TabIndex        =   40
         Top             =   2370
         Visible         =   0   'False
         Width           =   6825
         _Version        =   65536
         _ExtentX        =   12039
         _ExtentY        =   3201
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtFavorito 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   240
            TabIndex        =   42
            Text            =   "FAVORITO"
            Top             =   840
            Width           =   6405
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Informe o nome para desta consulta para gravar com Favorito :"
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
            Left            =   270
            TabIndex        =   41
            Top             =   540
            Width           =   5595
         End
      End
      Begin VB.Label LblFavoritos 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         Caption         =   "F A V O R I T O S"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   90
         TabIndex        =   9
         Top             =   90
         Width           =   11280
      End
   End
   Begin VB.Frame FraTotal 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6375
      Left            =   11040
      TabIndex        =   45
      Top             =   5940
      Width           =   11445
      Begin VB.TextBox TxtFraTotalDisp 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1605
         Left            =   3700
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   49
         Top             =   3900
         Width           =   7600
      End
      Begin VB.CommandButton CmdFraTotal 
         Height          =   600
         Left            =   100
         Picture         =   "FrmGridCapProcessoBI.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   47
         ToolTipText     =   "Retornar"
         Top             =   5600
         Width           =   11235
      End
      Begin VB.TextBox TxtFraTotal 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3105
         Left            =   3700
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   46
         Top             =   450
         Width           =   7600
      End
      Begin VB.Image Image5 
         BorderStyle     =   1  'Fixed Single
         Height          =   1950
         Left            =   700
         Picture         =   "FrmGridCapProcessoBI.frx":0614
         Stretch         =   -1  'True
         Top             =   1650
         Width           =   1995
      End
      Begin VB.Image Image4 
         BorderStyle     =   1  'Fixed Single
         Height          =   1950
         Left            =   1300
         Picture         =   "FrmGridCapProcessoBI.frx":184A
         Stretch         =   -1  'True
         Top             =   3500
         Width           =   1995
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FILTRO UTILIZADO"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   315
         Left            =   3700
         TabIndex        =   71
         Top             =   3600
         Width           =   7605
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1950
         Left            =   100
         Picture         =   "FrmGridCapProcessoBI.frx":47E7
         Stretch         =   -1  'True
         Top             =   150
         Width           =   1995
      End
      Begin VB.Label Label3 
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "   DESCRIÇÃO                                     VALOR"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   315
         Left            =   3700
         TabIndex        =   48
         Top             =   150
         Width           =   7605
      End
   End
   Begin Threed.SSFrame FraConsulta 
      Height          =   6700
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11818
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   7.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin Crystal.CrystalReport ImprimirXls 
         Left            =   10410
         Top             =   5700
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         Destination     =   2
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         PrintFileName   =   "C:\Linner\BI.Xls"
         PrintFileType   =   19
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Frame FraTipo 
         Height          =   6400
         Left            =   10710
         TabIndex        =   0
         Top             =   3120
         Width           =   11450
         Begin VB.OptionButton OptTipo 
            Caption         =   "Tipos de Descontos de Processos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Index           =   3
            Left            =   800
            TabIndex        =   4
            Top             =   3210
            Width           =   5000
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Tipos de Juros de Processos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Index           =   4
            Left            =   810
            TabIndex        =   5
            Top             =   3600
            Width           =   5000
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Movimentação de Processos Baixados"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Index           =   2
            Left            =   800
            TabIndex        =   3
            Top             =   2790
            Width           =   5000
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Movimentação de Processos em Aberto"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Index           =   1
            Left            =   800
            TabIndex        =   2
            Top             =   2400
            Width           =   5000
         End
         Begin VB.CommandButton CmdBi 
            Caption         =   "OK"
            Height          =   945
            Index           =   0
            Left            =   480
            Picture         =   "FrmGridCapProcessoBI.frx":57AA
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   4900
            Width           =   2265
         End
         Begin VB.CommandButton CmdBi 
            Caption         =   "Cancelar"
            Height          =   945
            Index           =   1
            Left            =   3330
            Picture         =   "FrmGridCapProcessoBI.frx":5AB4
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   4900
            Width           =   2265
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Movimentação de Processos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Index           =   0
            Left            =   800
            TabIndex        =   1
            Top             =   1965
            Value           =   -1  'True
            Width           =   5000
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "BI - Consulta Business Intelligence"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   630
            TabIndex        =   70
            Top             =   1260
            Width           =   4830
         End
         Begin VB.Image Image3 
            BorderStyle     =   1  'Fixed Single
            Height          =   4740
            Left            =   6390
            Picture         =   "FrmGridCapProcessoBI.frx":5DBE
            Stretch         =   -1  'True
            Top             =   750
            Width           =   4470
         End
      End
      Begin VB.CommandButton CmdMultiSelecao 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   4950
         Picture         =   "FrmGridCapProcessoBI.frx":92DE
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Selecionar os Registros Marcados na Lista"
         Top             =   4650
         Width           =   800
      End
      Begin VB.CommandButton CmdListaCampos 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   2310
         Picture         =   "FrmGridCapProcessoBI.frx":9BA8
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Carrega Lista de Valores Diponíveis"
         Top             =   4650
         Width           =   800
      End
      Begin VB.Frame FraRel 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2175
         Left            =   8760
         TabIndex        =   64
         Top             =   450
         Width           =   4245
         Begin VB.OptionButton OptRelTipo 
            Caption         =   "EXCEL      (XLS)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   225
            Index           =   2
            Left            =   2250
            TabIndex        =   67
            Top             =   650
            Width           =   1800
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   135
            Left            =   0
            Top             =   2040
            Width           =   4245
            _ExtentX        =   7488
            _ExtentY        =   238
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
            Picture         =   "FrmGridCapProcessoBI.frx":A472
            Value           =   50
         End
         Begin VB.CommandButton CmdRelCancel 
            Caption         =   "&Cancelar"
            Height          =   400
            Left            =   2100
            TabIndex        =   69
            Top             =   1590
            Width           =   2100
         End
         Begin VB.CommandButton CmdRelOk 
            Caption         =   "&Imprimir"
            Height          =   400
            Left            =   2100
            TabIndex        =   68
            Top             =   1170
            Width           =   2100
         End
         Begin VB.OptionButton OptRelTipo 
            Caption         =   "CRYSTAL (RPT)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   225
            Index           =   1
            Left            =   2250
            TabIndex        =   66
            Top             =   400
            Width           =   1800
         End
         Begin VB.OptionButton OptRelTipo 
            Caption         =   "NOTEPAD (TXT)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Index           =   0
            Left            =   2250
            TabIndex        =   65
            Top             =   150
            Value           =   -1  'True
            Width           =   1800
         End
         Begin VB.Image Image2 
            BorderStyle     =   1  'Fixed Single
            Height          =   1830
            Left            =   120
            Picture         =   "FrmGridCapProcessoBI.frx":A48E
            Stretch         =   -1  'True
            Top             =   180
            Width           =   1965
         End
      End
      Begin VB.ListBox ListaFiltro 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   870
         Left            =   2280
         TabIndex        =   58
         ToolTipText     =   "Duplo Click para Limpar Seleção Marcada          [Esc] Limpa todas as Seleções"
         Top             =   5400
         Width           =   7755
      End
      Begin VB.ListBox ListaSort 
         BackColor       =   &H80000018&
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
         Left            =   60
         TabIndex        =   57
         ToolTipText     =   "LIMPAR SELEÇÃO [Click] [Esc]"
         Top             =   5940
         Width           =   2235
      End
      Begin VB.ListBox ListaCampos 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1230
         Left            =   60
         Style           =   1  'Checkbox
         TabIndex        =   56
         ToolTipText     =   "Click Simples para Selecionar o Filtro   Click Duplo para Mostrar o Minimo e Maximo"
         Top             =   3300
         Width           =   2235
      End
      Begin VB.ListBox ListaDados 
         BackColor       =   &H80000018&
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
         ItemData        =   "FrmGridCapProcessoBI.frx":C72D
         Left            =   2280
         List            =   "FrmGridCapProcessoBI.frx":C72F
         MultiSelect     =   2  'Extended
         TabIndex        =   55
         ToolTipText     =   "Seleção Simples Duplo Click    Shift+ Click ou + Ctrl  MultiSeleção"
         Top             =   3348
         Width           =   4880
      End
      Begin VB.ComboBox ComboPeriodo 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   264
         Left            =   2280
         Sorted          =   -1  'True
         TabIndex        =   54
         Text            =   "ComboPeriodo"
         Top             =   3100
         Width           =   4880
      End
      Begin VB.ListBox ListaCamposTotais 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   450
         Left            =   60
         Style           =   1  'Checkbox
         TabIndex        =   53
         ToolTipText     =   "Click  Simples para Selecionar o Filtro da Lista de Totais"
         Top             =   5040
         Width           =   2235
      End
      Begin Threed.SSCommand CmdX2 
         Height          =   315
         Left            =   60
         TabIndex        =   51
         Top             =   2450
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         Caption         =   "*2"
         ForeColor       =   8388736
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   0
      End
      Begin VB.CheckBox ChkListaTotalDesc 
         Caption         =   "Concatenar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   10025
         TabIndex        =   50
         Top             =   6120
         Width           =   1365
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   9990
         Top             =   5700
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
      Begin VB.ListBox ListaTotalDesc 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1680
         Left            =   10025
         TabIndex        =   44
         ToolTipText     =   "Click  Duplo para Excluir"
         Top             =   4260
         Width           =   1400
      End
      Begin VB.Frame FraPeriodo 
         BackColor       =   &H00000080&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4875
         Left            =   7350
         TabIndex        =   37
         Top             =   5100
         Visible         =   0   'False
         Width           =   2360
         Begin VB.Timer TimerPeriodo 
            Enabled         =   0   'False
            Interval        =   5000
            Left            =   120
            Top             =   240
         End
         Begin VB.TextBox TxtPeriodo 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4450
            Left            =   60
            MultiLine       =   -1  'True
            TabIndex        =   38
            Text            =   "FrmGridCapProcessoBI.frx":C731
            ToolTipText     =   "CLICK PARA FECHAR"
            Top             =   360
            Width           =   2200
         End
         Begin VB.Label LblPeriodoTip 
            Alignment       =   2  'Center
            BackColor       =   &H00000080&
            BackStyle       =   0  'Transparent
            Caption         =   "Período"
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
            Height          =   315
            Left            =   0
            TabIndex        =   39
            Top             =   60
            Width           =   2355
         End
      End
      Begin VB.Timer Timer2Combo 
         Enabled         =   0   'False
         Interval        =   20000
         Left            =   6390
         Top             =   3180
      End
      Begin VB.Timer Timer1Combo 
         Enabled         =   0   'False
         Interval        =   9000
         Left            =   5940
         Top             =   3180
      End
      Begin VB.TextBox TxtInicial 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   7560
         TabIndex        =   14
         Text            =   "TxtInicial"
         Top             =   3180
         Width           =   3800
      End
      Begin VB.TextBox TxtFinal 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   7560
         TabIndex        =   16
         Text            =   "TxtFinal"
         Top             =   3450
         Width           =   3800
      End
      Begin VB.TextBox TxtParte 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   8250
         TabIndex        =   18
         Text            =   "TxtParte"
         Top             =   3720
         Width           =   3090
      End
      Begin MSAdodcLib.Adodc Data1 
         Height          =   2340
         Left            =   45
         Top             =   105
         Width           =   345
         _ExtentX        =   609
         _ExtentY        =   4128
         ConnectMode     =   0
         CursorLocation  =   2
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   1
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         Orientation     =   1
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   405
         Left            =   8550
         TabIndex        =   22
         ToolTipText     =   "Selecionar"
         Top             =   4080
         Width           =   900
         _Version        =   65536
         _ExtentX        =   1587
         _ExtentY        =   714
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":C737
      End
      Begin Threed.SSCommand CmdOrdemDes 
         Height          =   405
         Left            =   8100
         TabIndex        =   21
         ToolTipText     =   "Classificação Decrescente"
         Top             =   4080
         Width           =   405
         _Version        =   65536
         _ExtentX        =   706
         _ExtentY        =   706
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":E169
      End
      Begin Threed.SSCommand CmdOrdem 
         Height          =   405
         Left            =   7650
         TabIndex        =   20
         ToolTipText     =   "Classificação Crescente"
         Top             =   4080
         Width           =   405
         _Version        =   65536
         _ExtentX        =   706
         _ExtentY        =   706
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":E863
      End
      Begin Threed.SSCommand CmdOk 
         Height          =   405
         Left            =   7200
         TabIndex        =   19
         ToolTipText     =   "Selecionar e Gerar Filtro"
         Top             =   4080
         Width           =   405
         _Version        =   65536
         _ExtentX        =   706
         _ExtentY        =   706
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":EF5D
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   405
         Left            =   9450
         TabIndex        =   28
         ToolTipText     =   "Fechar e Sair"
         Top             =   4600
         Width           =   530
         _Version        =   65536
         _ExtentX        =   935
         _ExtentY        =   714
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":10557
      End
      Begin Threed.SSCommand CmdFavorito 
         Height          =   405
         Left            =   8100
         TabIndex        =   25
         ToolTipText     =   "Adcionar aos Favoritos"
         Top             =   4600
         Width           =   405
         _Version        =   65536
         _ExtentX        =   714
         _ExtentY        =   714
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":10871
      End
      Begin Threed.SSCommand CmdTexto 
         Height          =   405
         Left            =   7200
         TabIndex        =   24
         ToolTipText     =   "Gerar Arquivo Texto ou Relatório"
         Top             =   4600
         Width           =   405
         _Version        =   65536
         _ExtentX        =   714
         _ExtentY        =   714
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":1114B
      End
      Begin Threed.SSCommand CmdTotais 
         Height          =   405
         Left            =   8550
         TabIndex        =   26
         ToolTipText     =   "AGRUPAR TOTAIS (SELECIONE UMA COLUNA CLICANDO NO TOPO DO GRID) - Não utilize colunas de Valores"
         Top             =   4600
         Width           =   405
         _Version        =   65536
         _ExtentX        =   714
         _ExtentY        =   714
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":11CDD
      End
      Begin Threed.SSCommand CmdTotaisDesc 
         Height          =   405
         Left            =   9000
         TabIndex        =   27
         ToolTipText     =   "LIMPAR GRUPO DE TOTAIS"
         Top             =   4600
         Width           =   405
         _Version        =   65536
         _ExtentX        =   714
         _ExtentY        =   714
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":12EAF
      End
      Begin Threed.SSCommand CmdColTotal 
         Height          =   405
         Left            =   9510
         TabIndex        =   23
         ToolTipText     =   "Totaliza Colunas de Valores"
         Top             =   4080
         Width           =   495
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   714
         _StockProps     =   78
         BevelWidth      =   0
         Picture         =   "FrmGridCapProcessoBI.frx":13B01
      End
      Begin Threed.SSCommand CmdD2 
         Height          =   315
         Left            =   60
         TabIndex        =   52
         Top             =   2770
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         Caption         =   "/2"
         ForeColor       =   8421376
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   0
      End
      Begin VB.CommandButton CmdSobre 
         BackColor       =   &H80000018&
         Height          =   500
         Left            =   5760
         Picture         =   "FrmGridCapProcessoBI.frx":14783
         Style           =   1  'Graphical
         TabIndex        =   35
         ToolTipText     =   "Informações Operacionais"
         Top             =   4650
         Width           =   705
      End
      Begin VB.CommandButton CmsStart 
         BackColor       =   &H80000018&
         Height          =   500
         Left            =   6450
         Picture         =   "FrmGridCapProcessoBI.frx":14A8D
         Style           =   1  'Graphical
         TabIndex        =   36
         ToolTipText     =   "Fazer Nova Seleção de Vínculos"
         Top             =   4650
         Width           =   705
      End
      Begin VB.CommandButton CmdAbre 
         BackColor       =   &H80000018&
         Caption         =   "("
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Abrir parenteses na multi seleção"
         Top             =   4650
         Width           =   450
      End
      Begin VB.CommandButton CmdE 
         BackColor       =   &H80000018&
         Caption         =   "E"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   3570
         Style           =   1  'Graphical
         TabIndex        =   31
         ToolTipText     =   "Incluir mais uma condição única na multi seleção"
         Top             =   4650
         Width           =   450
      End
      Begin VB.CommandButton CmdOU 
         BackColor       =   &H80000018&
         Caption         =   "OU"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   4020
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Incluir mais uma condição alternativa na multi seleção"
         Top             =   4650
         Width           =   450
      End
      Begin VB.CommandButton CmdFecha 
         BackColor       =   &H80000018&
         Caption         =   ")"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   500
         Left            =   4470
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Fechar parenteses na multi seleção"
         Top             =   4650
         Width           =   450
      End
      Begin MSDataGridLib.DataGrid DBGrid1 
         Bindings        =   "FrmGridCapProcessoBI.frx":15357
         Height          =   2895
         Left            =   390
         TabIndex        =   72
         Top             =   120
         Width           =   11085
         _ExtentX        =   19553
         _ExtentY        =   5106
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   35
         BeginProperty Column00 
            DataField       =   "Entrada"
            Caption         =   "Entrada"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Processo"
            Caption         =   "Processo"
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
            DataField       =   "Empresa"
            Caption         =   "Emp"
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
            DataField       =   "Origem"
            Caption         =   "Origem"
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
            DataField       =   "Fornecedor"
            Caption         =   "Fornec"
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
         BeginProperty Column05 
            DataField       =   "NomeForn"
            Caption         =   "Nome Fornecedor"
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
         BeginProperty Column06 
            DataField       =   "FornecedorTipo"
            Caption         =   "Tipo Fornecedor"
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
         BeginProperty Column07 
            DataField       =   "Emissao"
            Caption         =   "Emissão"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column08 
            DataField       =   "Documento"
            Caption         =   "Documento"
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
         BeginProperty Column09 
            DataField       =   "Programacao"
            Caption         =   "Programação"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column10 
            DataField       =   "VlrDocumento"
            Caption         =   "Vlr.Documento"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column11 
            DataField       =   "VlrProcesso"
            Caption         =   "Vlr.Processo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column12 
            DataField       =   "PagamentoData"
            Caption         =   "Pagamento"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column13 
            DataField       =   "PagamentoBanco"
            Caption         =   "Bco.Pgto"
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
         BeginProperty Column14 
            DataField       =   "PagamentoValor"
            Caption         =   "Vlr.Pago"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column15 
            DataField       =   "PreDatado"
            Caption         =   "Pré Datado"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column16 
            DataField       =   "Banco"
            Caption         =   "Banco"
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
         BeginProperty Column17 
            DataField       =   "CF"
            Caption         =   "CF"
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
         BeginProperty Column18 
            DataField       =   "TipoEntrada"
            Caption         =   "Tp.Entr"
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
         BeginProperty Column19 
            DataField       =   "TipoEntradaNome"
            Caption         =   "Tipo de Entrada"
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
         BeginProperty Column20 
            DataField       =   "TipoPagamento"
            Caption         =   "Tp.Pgto"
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
         BeginProperty Column21 
            DataField       =   "TipoPagamentoNome"
            Caption         =   "Tipo de Pagamento"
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
         BeginProperty Column22 
            DataField       =   "OkBoleto"
            Caption         =   "Bol"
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
         BeginProperty Column23 
            DataField       =   "OkDesconto"
            Caption         =   "Desc"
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
         BeginProperty Column24 
            DataField       =   "OkContabil"
            Caption         =   "Cont"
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
         BeginProperty Column25 
            DataField       =   "OkMarcado"
            Caption         =   "Pap"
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
         BeginProperty Column26 
            DataField       =   "OkEfetivado"
            Caption         =   "Efet"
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
         BeginProperty Column27 
            DataField       =   "OkFinanceiro"
            Caption         =   "Fin"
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
         BeginProperty Column28 
            DataField       =   "GemRegistro"
            Caption         =   "Reg.Gems"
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
         BeginProperty Column29 
            DataField       =   "TipJuros"
            Caption         =   "Tip.Juros"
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
         BeginProperty Column30 
            DataField       =   "TipJurosNome"
            Caption         =   "Tip.Juros Nome"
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
         BeginProperty Column31 
            DataField       =   "TipJurosValor"
            Caption         =   "Tip.Juros Valor"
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
         BeginProperty Column32 
            DataField       =   "TipDesc"
            Caption         =   "Tip.Desc"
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
         BeginProperty Column33 
            DataField       =   "TipDescNome"
            Caption         =   "Tip.Desc.Nome"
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
         BeginProperty Column34 
            DataField       =   "TipDescValor"
            Caption         =   "Tip.Desc.Valor"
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
            BeginProperty Column00 
               Alignment       =   2
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnWidth     =   764,787
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnWidth     =   510,236
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               ColumnWidth     =   555,024
            EndProperty
            BeginProperty Column04 
               Alignment       =   2
               ColumnWidth     =   599,811
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   2264,882
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1500,095
            EndProperty
            BeginProperty Column07 
               Alignment       =   2
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column08 
               ColumnWidth     =   929,764
            EndProperty
            BeginProperty Column09 
               Alignment       =   2
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column10 
               Alignment       =   1
               ColumnWidth     =   1124,787
            EndProperty
            BeginProperty Column11 
               Alignment       =   1
               ColumnWidth     =   1094,74
            EndProperty
            BeginProperty Column12 
               Alignment       =   2
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column13 
               Alignment       =   2
               ColumnWidth     =   764,787
            EndProperty
            BeginProperty Column14 
               Alignment       =   1
               ColumnWidth     =   1094,74
            EndProperty
            BeginProperty Column15 
               Alignment       =   2
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column16 
               Alignment       =   2
               ColumnWidth     =   659,906
            EndProperty
            BeginProperty Column17 
               Alignment       =   2
               ColumnWidth     =   615,118
            EndProperty
            BeginProperty Column18 
               Alignment       =   2
               ColumnWidth     =   629,858
            EndProperty
            BeginProperty Column19 
               ColumnWidth     =   2204,788
            EndProperty
            BeginProperty Column20 
               Alignment       =   2
               ColumnWidth     =   689,953
            EndProperty
            BeginProperty Column21 
               ColumnWidth     =   2204,788
            EndProperty
            BeginProperty Column22 
               Alignment       =   2
               ColumnWidth     =   299,906
            EndProperty
            BeginProperty Column23 
               Alignment       =   2
               ColumnWidth     =   390,047
            EndProperty
            BeginProperty Column24 
               Alignment       =   2
               ColumnWidth     =   404,787
            EndProperty
            BeginProperty Column25 
               Alignment       =   2
               ColumnWidth     =   345,26
            EndProperty
            BeginProperty Column26 
               Alignment       =   2
               ColumnWidth     =   390,047
            EndProperty
            BeginProperty Column27 
               Alignment       =   2
               ColumnWidth     =   299,906
            EndProperty
            BeginProperty Column28 
               Alignment       =   2
               ColumnWidth     =   810,142
            EndProperty
            BeginProperty Column29 
               Alignment       =   2
               ColumnWidth     =   720
            EndProperty
            BeginProperty Column30 
               ColumnWidth     =   3795,024
            EndProperty
            BeginProperty Column31 
               Alignment       =   1
            EndProperty
            BeginProperty Column32 
               Alignment       =   2
               ColumnWidth     =   734,74
            EndProperty
            BeginProperty Column33 
               ColumnWidth     =   3795,024
            EndProperty
            BeginProperty Column34 
               Alignment       =   1
            EndProperty
         EndProperty
      End
      Begin VB.Label LblSort 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CLASSIFICAÇÃO"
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
         Height          =   240
         Left            =   60
         TabIndex        =   63
         Top             =   5715
         Width           =   2205
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "SELECIONAR"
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
         Left            =   60
         TabIndex        =   61
         ToolTipText     =   "Atenção para DATAS nulas use 00/00/0000"
         Top             =   3090
         Width           =   2235
      End
      Begin VB.Label LblPeriodo 
         Alignment       =   2  'Center
         BackColor       =   &H00000080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Per"
         ForeColor       =   &H80000005&
         Height          =   255
         Left            =   9720
         TabIndex        =   60
         ToolTipText     =   "CLICK PARA VER PERÍODOS"
         Top             =   5160
         Width           =   315
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CAMPOS TOTAIS"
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
         Left            =   60
         TabIndex        =   59
         Top             =   4800
         Width           =   2235
      End
      Begin VB.Label LblTotal 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "GRUPOS TOTAIS"
         ForeColor       =   &H80000005&
         Height          =   285
         Left            =   10025
         TabIndex        =   43
         Top             =   3990
         Width           =   1400
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "A :"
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
         Height          =   195
         Left            =   7250
         TabIndex        =   15
         Top             =   3480
         Width           =   255
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "DE:"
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
         Height          =   195
         Left            =   7250
         TabIndex        =   13
         Top             =   3210
         Width           =   330
      End
      Begin VB.Label LblDados 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DADOS SELECIONADOS EM CAMPOS COM OS FILTROS"
         ForeColor       =   &H80000005&
         Height          =   285
         Left            =   2280
         TabIndex        =   12
         Top             =   3100
         Width           =   4845
      End
      Begin VB.Label LblParte 
         AutoSize        =   -1  'True
         Caption         =   "OU PARTE:"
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
         Height          =   195
         Left            =   7250
         TabIndex        =   17
         Top             =   3780
         Width           =   1020
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FILTROS JÁ SELECIONADOS"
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
         Left            =   2280
         TabIndex        =   62
         Top             =   5160
         Width           =   7695
      End
   End
End
Attribute VB_Name = "FrmGridCapProcessoBI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Filtro As String
Dim NomFav As String
Dim RegFav As String
Dim TipFav As String
Dim Filtrar As Boolean
Dim FavoritoOk As Boolean
'*********************************************************************************************************************************
Dim CpoDes(99) As String
Dim CpoGri(99) As String
Dim CpoMas(99) As String
Dim CpoPdr(99) As String
Dim CpoTab(99) As String
Dim CpoTabBase(99) As String
Dim GrdCol(99) As Integer
Dim GrdTam(99) As Double
'*********************************************************************************************************************************
Dim SelCpo As String
Dim SelGri As String
Dim SelMas As String
'*********************************************************************************************************************************
Dim SqlBase As String
Dim SqlBotao As String
Dim SqlData As String
Dim SqlDataGeral As String
Dim SqlFrom As String
Dim SqlJoin As String
Dim SqlTotais As String
Dim SqlVisao As String
Dim SqlWhe As String
'*********************************************************************************************************************************
Dim TblReg As Recordset
'*********************************************************************************************************************************
Dim Titulo As String
Dim TitutoTam As Integer

'*********************************************************************************************************************************
Dim ResumoCol  As Integer
Dim ResumoDad  As String
'*********************************************************************************************************************************
Dim FormOk As Boolean
'*********************************************************************************************************************************
Dim Tempo As Double
'*********************************************************************************************************************************
Dim FiltroPrincipal As String
Dim Formulario As String
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Screen.MousePointer = vbHourglass
    Data1.ConnectionString = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Formulario = UCase(Mid(Me.Name, 4))
    '****************************************************************************************************************************
    FraConsulta.Left = 30
    FraConsulta.Top = 0
    FraFavorito.Left = 30
    FraFavorito.Top = 0
    FraFavorito.Height = 6345
    FraFavorito.Width = 11445
    FraConsulta.Visible = False
    FraFavorito.Visible = False
    '****************************************************************************************************************************
    FraTipo.Visible = True
    FraTipo.Top = 0
    FraTipo.Left = 0
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    FraTotal.Top = 50
    FraTotal.Left = 50
    FraTotal.Visible = False
    '****************************************************************************************************************************
    FormOk = False
    FraPeriodo.Left = 7620
    FraPeriodo.Top = 540
    LblOpcao = "Data"
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    LblParte.Visible = False
    TxtParte.Visible = False
    '****************************************************************************************************************************
    Tempo = Timer
    '****************************************************************************************************************************
    FraFavorito.Visible = True
    DoEvents
    Favoritos
    FormOk = True
    '****************************************************************************************************************************
    FraRel.Visible = False
    FraRel.Top = 2970
    FraRel.Left = 7170
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdBi_Click(Index As Integer)
    If Index = 0 Then
        Data1.RecordSource = "SELECT 1 FROM DUAL"
        Data1.Refresh
        Tabela
        '****************************************************************************************************************************
        On Error GoTo 1000
        For A = 0 To 99
            If A > 0 Then DBGrid1.Columns(A).Visible = False
            GrdTam(A) = Int(DBGrid1.Columns(A).Width)
        Next A
1000
        '****************************************************************************************************************************
        ListaCamposTotais.Selected(0) = True
        ListaCampos.Selected(0) = True
        FraTipo.Visible = False
        ColunaObrigatoria
    Else
       Unload Me
    End If
End Sub
Private Sub Tabela()
    FiltroPrincipal = "Entrada"
    '**************************************************************************************************************************************************************************
    '                                                      [Descrição]         [Mascara]        [Tabela.Campo]                [CampoGrid]           Coluna Grid
    '**************************************************************************************************************************************************************************
                                AA = 0:      CpoPdr(AA) = "[Entrada           ][D##/##/####    ][CapProcesso.Entrada         ][Entrada          ]": GrdCol(AA) = 0
                                AA = AA + 1: CpoPdr(AA) = "[Processo          ][C######-##     ][CapProcesso.Processo        ][Processo         ]": GrdCol(AA) = 1
                                AA = AA + 1: CpoPdr(AA) = "[Empresa           ][C##            ][CapProcesso.Empresa         ][Empresa          ]": GrdCol(AA) = 2
                                AA = AA + 1: CpoPdr(AA) = "[Origem            ][C##            ][CapProcesso.Origem          ][Origem           ]": GrdCol(AA) = 3
                                AA = AA + 1: CpoPdr(AA) = "[Fornecedor        ][C#####-D       ][CapProcesso.Fornecedor      ][Fornecedor       ]": GrdCol(AA) = 4
                                AA = AA + 1: CpoPdr(AA) = "[Fornecedor Nome   ][L              ][CadFornecedor.Razao         ][NomeForn         ]": GrdCol(AA) = 5
                                AA = AA + 1: CpoPdr(AA) = "[Fornecedor Tipo   ][L              ][CadFornecedorTipo.Nome      ][FornecedorTipo   ]": GrdCol(AA) = 6
                                AA = AA + 1: CpoPdr(AA) = "[Emissao           ][D##/##/####    ][CapProcesso.Emissao         ][Emissao          ]": GrdCol(AA) = 7
                                AA = AA + 1: CpoPdr(AA) = "[Documento         ][C              ][CapProcesso.Documento       ][Documento        ]": GrdCol(AA) = 8
                                AA = AA + 1: CpoPdr(AA) = "[Programacao       ][D##/##/####    ][CapProcesso.Programacao     ][Programacao      ]": GrdCol(AA) = 9
If OptTipo(3) = True Or OptTipo(4) = True Then
                                AA = AA + 1: CpoPdr(AA) = "[Vlr Documento     ][V              ][CapProcesso.VlrDocumento    ][VlrDocumento     ]": GrdCol(AA) = 10
                                AA = AA + 1: CpoPdr(AA) = "[Vlr Processo      ][V              ][CapProcesso.VlrProcesso     ][VlrProcesso      ]": GrdCol(AA) = 11
Else
                                AA = AA + 1: CpoPdr(AA) = "[Vlr Documento     ][N              ][CapProcesso.VlrDocumento    ][VlrDocumento     ]": GrdCol(AA) = 10
                                AA = AA + 1: CpoPdr(AA) = "[Vlr Processo      ][N              ][CapProcesso.VlrProcesso     ][VlrProcesso      ]": GrdCol(AA) = 11
     If OptTipo(1) = False Then AA = AA + 1: CpoPdr(AA) = "[Pagamento Data    ][D##/##/####    ][CapProcesso.PagamentoData   ][PagamentoData    ]": GrdCol(AA) = 12
     If OptTipo(1) = False Then AA = AA + 1: CpoPdr(AA) = "[Pagamento Banco   ][C###           ][CapProcesso.PagamentoBanco  ][PagamentoBanco   ]": GrdCol(AA) = 13
     If OptTipo(1) = False Then AA = AA + 1: CpoPdr(AA) = "[Pagamento Valor   ][N              ][CapProcesso.PagamentoValor  ][PagamentoValor   ]": GrdCol(AA) = 14
     If OptTipo(1) = False Then AA = AA + 1: CpoPdr(AA) = "[PreDatado         ][D##/##/####    ][CapProcesso.PreDatado       ][PreDatado        ]": GrdCol(AA) = 15
                                AA = AA + 1: CpoPdr(AA) = "[Banco             ][C###           ][CapProcesso.Banco           ][Banco            ]": GrdCol(AA) = 16
                                AA = AA + 1: CpoPdr(AA) = "[CF                ][C#######       ][CapProcesso.CF              ][CF               ]": GrdCol(AA) = 17
                                AA = AA + 1: CpoPdr(AA) = "[TipoEntrada       ][C###           ][CapProcesso.TipoEntrada     ][TipoEntrada      ]": GrdCol(AA) = 18
                                AA = AA + 1: CpoPdr(AA) = "[TipoEntrada Nome  ][L              ][CadTipoMovimentoE.Nome      ][TipoEntradaNome  ]": GrdCol(AA) = 19
                                AA = AA + 1: CpoPdr(AA) = "[TipoPagamento     ][C###           ][CapProcesso.TipoPagamento   ][TipoPagamento    ]": GrdCol(AA) = 20
                                AA = AA + 1: CpoPdr(AA) = "[TipoPagamento Nome][L              ][CadTipoMovimentoP.Nome      ][TipoPagamentoNome]": GrdCol(AA) = 21
                                AA = AA + 1: CpoPdr(AA) = "[OkBoleto          ][C              ][CapProcesso.OkBoleto        ][OkBoleto         ]": GrdCol(AA) = 22
                                AA = AA + 1: CpoPdr(AA) = "[OkDesconto        ][C              ][CapProcesso.OkDesconto      ][OkDesconto       ]": GrdCol(AA) = 23
                                AA = AA + 1: CpoPdr(AA) = "[OkContabil        ][C              ][CapProcesso.OkContabil      ][OkContabil       ]": GrdCol(AA) = 24
                                AA = AA + 1: CpoPdr(AA) = "[OkMarcado         ][C              ][CapProcesso.OkMarcado       ][OkMarcado        ]": GrdCol(AA) = 25
                                AA = AA + 1: CpoPdr(AA) = "[OkEfetivado       ][C              ][CapProcesso.OkEfetivado     ][OkEfetivado      ]": GrdCol(AA) = 26
                                AA = AA + 1: CpoPdr(AA) = "[OkFinanceiro      ][C              ][CapProcesso.OkFinanceiro    ][OkFinanceiro     ]": GrdCol(AA) = 27
                                AA = AA + 1: CpoPdr(AA) = "[GemRegistro       ][C########      ][CapProcesso.GemRegistro     ][GemRegistro      ]": GrdCol(AA) = 28
End If
If OptTipo(3) = True Then
                                AA = AA + 1: CpoPdr(AA) = "[TipoDesc          ][C###           ][CapProcessoDescTipo.Tipo    ][TipDesc          ]": GrdCol(AA) = 32
                                AA = AA + 1: CpoPdr(AA) = "[TipoDescNome      ][L              ][CadTipoMovimentoD.Nome      ][TipDescNome      ]": GrdCol(AA) = 33
                                AA = AA + 1: CpoPdr(AA) = "[TipoDescValor     ][N              ][CapProcessoDescTipo.Valor   ][TipDescValor     ]": GrdCol(AA) = 34
End If
If OptTipo(4) = True Then
                                AA = AA + 1: CpoPdr(AA) = "[TipoJur           ][C###           ][CapProcessoJurTipo.Tipo     ][TipJur           ]": GrdCol(AA) = 32
                                AA = AA + 1: CpoPdr(AA) = "[TipoJurNome       ][L              ][CadTipoMovimentoD.Nome      ][TipJurNome       ]": GrdCol(AA) = 33
                                AA = AA + 1: CpoPdr(AA) = "[TipoJurValor      ][N              ][CapProcessoJurTipo.Valor    ][TipJurValor      ]": GrdCol(AA) = 34
End If
                                
    ComboPeriodo.Clear
    Periodo
    TxtPeriodo = ""
    For A = 1 To 23
        ComboPeriodo.AddItem PeriodoTipo(A)
        TxtPeriodo = TxtPeriodo + PeriodoTipo(A) + vbCrLf
    Next A
    TipFav = "  "
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
    '****************************************************************************************************************************
    ListaCampos.Clear
    ListaCamposTotais.Clear
    ListaTotalDesc.Clear
    ListaDados.Clear
    ListaFiltro.Clear
    ListaSort.Clear
    SqlBase = " SELECT " + Chr(13)
    For A = 0 To AA
        AI = InStr(1, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoDes(A) = Trim(Mid(CpoPdr(A), AI, AT))
        AI = InStr(AF, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoMas(A) = Trim(Mid(CpoPdr(A), AI, AT))
        AI = InStr(AF, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoTabBase(A) = Trim(Mid(CpoPdr(A), AI, AT))
        If CpoMas(A) <> "V" Then
           CpoTab(A) = Trim(Mid(CpoPdr(A), AI, AT))
        Else
           CpoTab(A) = MSqlVar(Trim(Mid(CpoPdr(A), AI, AT)))
        End If
        AI = InStr(AF, CpoPdr(A), "[") + 1: AF = InStr(AI, CpoPdr(A), "]"): AT = AF - AI
        CpoGri(A) = Trim(Mid(CpoPdr(A), AI, AT))
        ListaCampos.AddItem Left(CpoDes(A) + Space(30), 30) + Left(CpoMas(A) + Space(30), 30) + Left(CpoTabBase(A) + Space(135), 135) + CpoGri(A)
        If CpoMas(A) = "N" Then
            ListaCamposTotais.AddItem Left(CpoDes(A) + Space(30), 30) + Left(CpoMas(A) + Space(30), 30) + Left(CpoTabBase(A) + Space(135), 135) + CpoGri(A)
        End If
              SqlBase = SqlBase + " " + CpoTab(A) + " AS " + CpoGri(A)
        Tabels = Left(CpoTabBase(A), InStr(CpoTabBase(A), ".") - 1)
        If AA <> A Then SqlBase = SqlBase + "," + Chr(13) Else SqlBase = SqlBase + " "
    Next A
    SqlFrom = " FROM " + Chr(13)
    SqlFrom = SqlFrom + " CapProcesso , " + Chr(13)
    SqlFrom = SqlFrom + " CadFornecedor , " + Chr(13)
    SqlFrom = SqlFrom + " CadFornecedorTipo," + Chr(13)
    SqlFrom = SqlFrom + " CadTipoMovimento CadTipoMovimentoE," + Chr(13)
    SqlFrom = SqlFrom + " CadTipoMovimento CadTipoMovimentoP"
    If OptTipo(3) = True Then
       SqlFrom = SqlFrom + ",CadTipoMovimento CadTipoMovimentoJ,CapProcessoJurTipo"
    End If
    If OptTipo(4) = True Then
       SqlFrom = SqlFrom + ",CadTipoMovimento CadTipoMovimentoD,CapProcessoJurTipo"
    End If
    SqlFrom = SqlFrom + Chr(13)
              SqlJoin = " WHERE CadFornecedor.Codigo = CapProcesso.Fornecedor" + Chr(13)
    SqlJoin = SqlJoin + " AND   CadFornecedorTipo.Codigo = CadFornecedor.Tipo" + Chr(13)
    SqlJoin = SqlJoin + " AND   CapProcesso.TipoEntrada = CadTipoMovimentoE.Codigo" + Chr(13)
    SqlJoin = SqlJoin + " AND   CapProcesso.TipoPagamento = CadTipoMovimentoP.Codigo"
    If OptTipo(1) = True Then
        SqlJoin = SqlJoin + Chr(13) + " AND   CapProcesso.PagamentoFlag = " + MSqlStr("00000000")
    End If
    If OptTipo(2) = True Then
        SqlJoin = SqlJoin + Chr(13) + " AND   CapProcesso.PagamentoFlag <> " + MSqlStr("00000000")
    End If
   If OptTipo(3) = True Then
       SqlJoin = SqlJoin + Chr(13) + " AND   CapProcesso.Processo = CapProcessoJurTipo.Processo" + Chr(13)
       SqlJoin = SqlJoin + " AND   CapProcessoJurTipo.Tipo = CadTipoMovimentoJ.Codigo"
    End If
    If OptTipo(4) = True Then
        SqlFrom = SqlFrom + " ,CapProcessoDescTipo"
       SqlJoin = SqlJoin + Chr(13) + " AND   CapProcesso.Processo = CapProcessoDescTipo.Processo" + Chr(13)
       SqlJoin = SqlJoin + " AND   CapProcessoDescTipo.Tipo = CadTipoMovimentoE.Codigo"
    End If

    '****************************************************************************************************************************
    SqlJoin = SqlJoin + SqlBotao
    '****************************************************************************************************************************
    If InStr(UCase(SqlJoin), "WHERE") <> 0 Then
        SqlWhere = "AND" + Chr(13)
    Else
        SqlWhere = "WHERE" + Chr(13)
    End If
    SqlBase = SqlBase + SqlFrom + " " + SqlJoin + Chr(13)
    SqlVisao = " " + SqlFrom + " " + SqlJoin + Chr(13)
End Sub
Private Function ColSel(ByVal Coluna As Integer) As Integer
    For ALoop = 0 To 99
        If GrdCol(ALoop) = Coluna Then
           ColSel = ALoop
           Exit For
        End If
    Next ALoop
End Function

Private Sub TxtInicial_GotFocus()
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
End Sub

Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        TxtFinal.SetFocus
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Transfere
    End If
End Sub
Private Sub TxtInicial_LostFocus()
    If SelMas = "" Then TxtInicial = "": Exit Sub
    If TxtInicial = "" Then Exit Sub
    If SelMas = "L" Then Exit Sub
    MascTip = Mid(SelMas, 2, Len(SelMas) - 1)
    If (Left(SelMas, 1) = "C" Or Left(SelMas, 1) = "D") And Len(SelMas) > 1 Then
        If Right(SelMas, 2) = "-D" Then
            If Left(Right(TxtInicial, 2), 1) = "-" Then TxtInicial = Left(TxtInicial, Len(TxtInicial) - 2)
            MascTip = Mid(SelMas, 2, Len(SelMas) - 3)
        End If
        MascMsg = "Nao": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet$
        If Right(SelMas, 2) = "-D" Then
            CodDac = TxtInicial: CalcDac: TxtInicial = CodDac
        End If
    End If
    If TxtFinal = "" Then Exit Sub
End Sub
Private Sub TxtFinal_GotFocus()
    If Left(SelMas, 1) = "D" Then MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtParte.Visible = True Then
            TxtParte.SetFocus
        Else
            CmdOK.SetFocus
        End If
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Transfere
    End If
End Sub
Private Sub TxtFinal_LostFocus()
    If SelMas = "" Then TxtInicial = "": Exit Sub
    If TxtFinal = "" Then Exit Sub
    If SelMas = "L" Then Exit Sub
    MascTip = Mid(SelMas, 2, Len(SelMas) - 1)
    If (Left(SelMas, 1) = "C" Or Left(SelMas, 1) = "D") And Len(SelMas) > 1 Then
        If Right(SelMas, 2) = "-D" Then
            If Left(Right(TxtFinal, 2), 1) = "-" Then TxtFinal = Left(TxtFinal, Len(TxtFinal) - 2)
            MascTip = Mid(SelMas, 2, Len(SelMas) - 3)
        End If
        MascMsg = "Nao": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet$
        If Right(SelMas, 2) = "-D" Then
            CodDac = TxtFinal: CalcDac: TxtFinal = CodDac
        End If
    End If
    If (Left(SelMas, 1) = "N" And MVal(TxtFinal) < MVal(TxtInicial)) Then
        MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbInformation, "Atenção ..."
        TxtInicial.SetFocus
    End If
    If Left(SelMas, 1) = "N" Then Exit Sub
    If (Left(SelMas, 1) <> "D" And TxtFinal < TxtInicial) Then
        MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbInformation, "Atenção ..."
        TxtInicial.SetFocus
    End If
    If Left(SelMas, 1) = "D" Then
        If MVal(TxtFinal) <> 0 Or MVal(TxtInicial) <> 0 Then
           TxtInicial.SetFocus
           Exit Sub
        End If
        If CDate(TxtFinal) < CDate(TxtInicial) Then
            MsgBox UCase(SelCol + " inicial Maior que " + SelCol + " final"), vbExclamation, "Atenção ! ! !"
            TxtInicial.SetFocus
        End If
    End If
End Sub
Private Sub TxtParte_(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtParte_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar.SetFocus
        Exit Sub
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Transfere
    End If
End Sub
Private Sub CmdFiltrar_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    On Error Resume Next: DataGrid.ToolTipText = "TRANSFERIR  [Enter ou Esc]    FILTRO DINÂMICO [Marcar e Clique Duplo]"
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdFiltrar_Click
    End If
End Sub
Private Sub Transfere()
    On Error Resume Next
    Transfer = DBGrid1.Columns(0)
    Unload Me
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub MCalcDac()
    Calcular = 0: WZA = Left(CodDac, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    CodDac = Left(CodDac, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub ListaCampos_Click()
    '****************************************************************************************************************************
    ListaDados.Clear
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    '****************************************************************************************************************************
    For A = 0 To ListaCampos.ListCount - 1
        DBGrid1.Columns(GrdCol(A)).Visible = False
    Next A
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then
            DBGrid1.Columns(GrdCol(A)).Visible = True
        End If
    Next A
    '****************************************************************************************************************************
    If Left(CpoMas(ListaCampos.ListIndex), 1) = "D" Then
        ComboPeriodo.Visible = True
        Timer1Combo.Enabled = True
        Timer2Combo.Enabled = False
        ComboPeriodo = PeriodoTipo(1)
    Else
        ComboPeriodo.Visible = False
        Timer1Combo.Enabled = False
        Timer2Combo.Enabled = False
        ComboPeriodo = ""
    End If
    '****************************************************************************************************************************
    QtdSel = 0
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then QtdSel = QtdSel + 1
    Next A
    If QtdSel = 0 Then
        ListaCampos.Selected(0) = True
    End If
    If FormOk = False Then Exit Sub
    CmdListaCampos.ToolTipText = "Carrega Lista de Valores Diponíveis para " + Trim(Left(ListaCampos, 30))
    TxtInicial.ToolTipText = Trim(Left(ListaCampos, 30))
    TxtFinal.ToolTipText = Trim(Left(ListaCampos, 30))
    TxtParte.ToolTipText = Trim(Left(ListaCampos, 30))
    SelMas = Trim(Mid(ListaCampos, 31, 30))
    SelCpo = Trim(Mid(ListaCampos, 61, 135))
    SelGri = Trim(Mid(ListaCampos, 196, 25))
    '****************************************************************************************************************************
    If UCase(Trim(Left(ListaCampos.List(ListaCampos.ListIndex), 30))) = UCase("Data") Then
       If UCase(MChrDos(App.EXEName, False)) = UCase("Contabil") Then
         If ListaFiltro.ListCount = 0 Then
            TxtInicial = MDataPri(TblWorkEmp("Data"))
            TxtFinal = MDataUlt(TblWorkEmp("Data"))
         End If
       End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub ListaCampos_LostFocus()
    ColunaObrigatoria
End Sub
Private Sub ColunaObrigatoria()
    ListaCampos.Selected(ColSel(0)) = True   ' Entrada
    ListaCampos.Selected(ColSel(1)) = True   ' Processo
    ListaCampos.Selected(ColSel(2)) = True   ' Empresa
End Sub
Private Sub ListaCampos_DblClick()
    If TestarExpressao = False Then Exit Sub
    TestaFiltroPrincipal
    '****************************************************************************************************************************
    ListaCampos.Selected(ListaCampos.ListIndex) = True
    '****************************************************************************************************************************
    If FormOk = False Then Exit Sub
    Screen.MousePointer = vbHourglass
    CmdListaCampos.ToolTipText = "Carrega Lista de Valores Diponíveis para " + Trim(Left(ListaCampos, 30))
    TxtInicial.ToolTipText = Trim(Left(ListaCampos, 30))
    TxtFinal.ToolTipText = Trim(Left(ListaCampos, 30))
    TxtParte.ToolTipText = Trim(Left(ListaCampos, 30))
    '****************************************************************************************************************************
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
    TipFav = "  "
    ListaDados.Clear
    SelMas = Trim(Mid(ListaCampos, 31, 30))
    SelCpo = Trim(Mid(ListaCampos, 61, 135))
    SelGri = Trim(Mid(ListaCampos, 196, 25))
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TxtInicial = "": TxtFinal = "": TxtParte = ""
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT MIN(" + SelCpo + ")" + SqlVisao
    If ListaFiltro.ListCount <> 0 Then
        '****************************************************************************************************************************
        If InStr(UCase(SQL + SqlVisao), "WHERE") = 0 Then
            SqlWhe = " WHERE "
        Else
            SqlWhe = " AND   "
        End If
        '****************************************************************************************************************************
        For A = 0 To ListaFiltro.ListCount - 1
             SqlBas = Mid(ListaFiltro.List(A), 111)
             SqlWhe = SqlWhe + " " + SqlBas
        Next A
        '****************************************************************************************************************************
        SQL = SQL + SqlWhe
    End If
    Set TblReg = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblReg(0)) Then
        TxtInicial = Trim(TblReg(0))
    End If
    Set TblReg = Nothing
    If Left(SelMas, 1) = "D" Then
        MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT MAX(" + SelCpo + ")" + SqlVisao
    If ListaFiltro.ListCount <> 0 Then
        '****************************************************************************************************************************
        If InStr(UCase(SQL + SqlVisao), "WHERE") = 0 Then
            SqlWhe = " WHERE "
        Else
            SqlWhe = " AND   "
        End If
        '****************************************************************************************************************************
        For A = 0 To ListaFiltro.ListCount - 1
             SqlBas = Mid(ListaFiltro.List(A), 111)
             SqlWhe = SqlWhe + " " + SqlBas
        Next A
        '****************************************************************************************************************************
        SQL = SQL + SqlWhe
    End If
    Set TblReg = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblReg(0)) Then
        TxtFinal = Trim(TblReg(0))
    End If
    Set TblReg = Nothing
    If Left(SelMas, 1) = "D" Then
        MascMsg = "Nao": MascTip = Mid(SelMas, 2): MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
    End If
    If Left(SelMas, 1) = "L" Then
        TxtParte = ""
        LblParte.Visible = True
        TxtParte.Visible = True
    Else
        TxtParte = ""
        LblParte.Visible = False
        TxtParte.Visible = False
    End If
    If Left(SelMas, 1) = "D" Then
        ComboPeriodo.Visible = True
        Timer1Combo.Enabled = True
        Timer2Combo.Enabled = False
        ComboPeriodo = PeriodoTipo(1)
    End If
    '****************************************************************************************************************************
    TxtInicial.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Function TestarExpressao() As Boolean
    If ListaFiltro.ListCount = 0 Then
       Exit Function
    End If
    TestarExpressao = False
    '*********************************************************************************************************************************
    TxtFavorito = ""
    '*********************************************************************************************************************************
    TestaParametro = ""
    For A = 0 To ListaFiltro.ListCount - 1
       SqlBas = Mid(ListaFiltro.List(A), 111)
       TestaParametro = TestaParametro + " " + SqlBas
    Next A
    '*********************************************************************************************************************************
    TestaParametro = Replace(TestaParametro, Chr(13), "")
    TestaParametro = Replace(TestaParametro, " ", "")
    If InStr(TestaParametro, "()") <> 0 Then
       MsgBox "Parenteses desnecessarios , sem instrução dentro", vbCritical, "Atenção ..."
       ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
       ListaFiltro.SetFocus
       Exit Function
    End If
    Ok = 0
    For A = 0 To ListaFiltro.ListCount - 1
       Ok = Ok + MOcor(Mid(ListaFiltro.List(A), 111), "(")
       Ok = Ok - MOcor(Mid(ListaFiltro.List(A), 111), ")")
    Next A
    If Ok <> 0 Then
       MsgBox "Parenteses não fechados corretamente", vbCritical, "Atenção ..."
       ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
       ListaFiltro.SetFocus
       '****************************************************************************************************************************
       Screen.MousePointer = 0
       Exit Function
    End If
    '*********************************************************************************************************************************
    Okk = True
    A = 0
    If Len(ListaFiltro.List(A)) < 111 Then Okk = False
    If Trim(Right(ListaFiltro.List(A), 4) = " AND") Then Okk = False
    If Trim(Right(ListaFiltro.List(A), 3) = " OR") Then Okk = False
    If InStr(Replace(Mid(ListaFiltro.List(A), 111), " ", ""), "AND)") <> 0 Then Okk = False
    If InStr(Replace(Mid(ListaFiltro.List(A), 111), " ", ""), "OR)") <> 0 Then Okk = False
    If InStr(Replace(Right(Trim(ListaFiltro.List(A)), 3), " ", ""), "AND") <> 0 Then Okk = False
    If InStr(Replace(Right(Trim(ListaFiltro.List(A)), 3), " ", ""), "OR") <> 0 Then Okk = False
    If Okk = False Then
       MsgBox "Expressão não Aberta corretamente", vbCritical, "Atenção ..."
       ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
       ListaFiltro.SetFocus
       '****************************************************************************************************************************
       Screen.MousePointer = 0
       Exit Function
    End If
    '*********************************************************************************************************************************
    Okk = True
    A = ListaFiltro.ListCount - 1
    If Len(ListaFiltro.List(A)) < 111 Then Okk = False
    If Trim(Right(ListaFiltro.List(A), 4) = " AND") Then Okk = False
    If Trim(Right(ListaFiltro.List(A), 3) = " OR") Then Okk = False
    If InStr(Replace(Mid(ListaFiltro.List(A), 111), " ", ""), "AND)") <> 0 Then Okk = False
    If InStr(Replace(Mid(ListaFiltro.List(A), 111), " ", ""), "OR)") <> 0 Then Okk = False
    If InStr(Replace(Right(Trim(ListaFiltro.List(A)), 3), " ", ""), "AND") <> 0 Then Okk = False
    If InStr(Replace(Right(Trim(ListaFiltro.List(A)), 3), " ", ""), "OR") <> 0 Then Okk = False
    If Okk = False Then
       MsgBox "Expressão não Fechada Corretamente", vbCritical, "Atenção ..."
       ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
       ListaFiltro.SetFocus
       '****************************************************************************************************************************
       Screen.MousePointer = 0
       Exit Function
    End If
    TestarExpressao = True
End Function

Private Sub CmdListaCampos_Click()
    If ListaFiltro.ListCount = 0 And UCase(MRight(Trim(Mid(ListaCampos, 61, 135)), ".")) <> UCase(FiltroPrincipal) Then
        MsgBox "Faça uma Pré Seleção antes ...", vbExclamation, "Atenção ..."
        CmdFiltrar.SetFocus
        Exit Sub
    End If
    If UCase(MRight(Trim(Mid(ListaCampos, 61, 135)), ".")) <> UCase(FiltroPrincipal) Then
      If TestarExpressao = False Then Exit Sub
      TestaFiltroPrincipal
    End If
    If ListaCampos.ListIndex < 0 Then ListaCampos.ListIndex = 0
    '****************************************************************************************************************************
    ListaCampos.Selected((ListaCampos.ListIndex)) = True
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
    TipFav = "  "
    Screen.MousePointer = vbHourglass
    SelCpo = Trim(Mid(ListaCampos, 61, 135))
    SelGri = Trim(Mid(ListaCampos, 196, 25))
    '****************************************************************************************************************************
    If InStr(UCase(SqlSel + SqlVisao), "WHERE") = 0 Then
        SqlWhe = " WHERE "
    Else
        If UCase(MRight(Trim(Mid(ListaCampos, 61, 135)), ".")) <> UCase(FiltroPrincipal) Then
           SqlWhe = " AND   "
        Else
           SqlWhe = ""
        End If
    End If
    '****************************************************************************************************************************
    For A = 1 To ListaFiltro.ListCount
        SqlBas = Mid(ListaFiltro.List(A - 1), 111)
        SqlWhe = SqlWhe + " " + SqlBas
    Next A
    '****************************************************************************************************************************
    SQL = UCase("SELECT " + SelCpo + " AS Dados " + SqlVisao + SqlWhe)
    '****************************************************************************************************************************
    SQL = SQL + " GROUP BY " + SelCpo
    Set TblDados = AbreTabela.SqlSELECT(SQL)
    ListaDados.Clear
    If Not (TblDados.EOF) Then
        TblDados.MoveFirst
        While Not (TblDados.EOF)
            If Not IsNull((TblDados("Dados"))) Then ListaDados.AddItem (TblDados("Dados"))
            TblDados.MoveNext
        Wend
    End If
    Set TblDados = Nothing
100
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    LblParte.Visible = False
    TxtParte.Visible = False
    Screen.MousePointer = 0
End Sub
Private Sub ComboPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        ComboPeriodo.Visible = False
        Timer1Combo.Enabled = False
        Timer2Combo.Enabled = False
    End If
End Sub
Private Sub ComboPeriodo_DropDown()
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = True
End Sub
Private Sub ComboPeriodo_Click()
    TipFav = Mid(ComboPeriodo, 2, 2)
    AnalisarPeriodo
    CmdOk_Click
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
End Sub
Private Sub ListaDados_DblClick()
    If TxtInicial = "" Then TxtInicial = ListaDados
    TxtFinal = ListaDados
    If TxtFinal < TxtInicial Then
        TxtInicial = ListaDados
        TxtFinal = ""
    End If
End Sub
Private Sub ListaDados_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        TxtInicial = ""
        TxtFinal = ""
    End If
End Sub
'*********************************************************************************************************************************
Private Sub CmdAbre_Click()
    ListaFiltro.AddItem Left("(" + Space(100), 100) + Space(10) + "("
    ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
End Sub
Private Sub CmdE_Click()
    ListaFiltro.AddItem Left("E  " + Space(100), 100) + Space(10) + "AND"
    ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
End Sub
Private Sub CmdOU_Click()
    ListaFiltro.AddItem Left("OU " + Space(100), 100) + Space(10) + "OR "
    ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
End Sub
Private Sub CmdFecha_Click()
    ListaFiltro.AddItem Left(")" + Space(100), 100) + Space(10) + ")"
    ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
End Sub
Private Sub CmdMultiSelecao_Click()
    If ListaDados.ListCount = 0 Then Exit Sub
    Itens = 0
    For SelListaDados = 0 To ListaDados.ListCount - 1
        If ListaDados.Selected(SelListaDados) = True Then
            Itens = Itens + 1
        End If
    Next SelListaDados
    If Itens = 0 Then
        MsgBox "Marque no mínimo um item da Lista ...", vbExclamation, "Atenção ..."
        ListaDados.SetFocus
        Exit Sub
    End If
    TestaFiltroPrincipal
    ListaFiltro.AddItem ("E  ")
    If Itens <> 1 Then ListaFiltro.AddItem ("(  ")
    ItensOk = 0
    For SelListaDados = 0 To ListaDados.ListCount - 1
        If ListaDados.Selected(SelListaDados) = True Then
            TxtInicial = ListaDados.List(SelListaDados)
            TxtFinal = ListaDados.List(SelListaDados)
            GeraFiltro
            ItensOk = ItensOk + 1
            If Itens <> 1 Then
                If ItensOk = Itens Then
                    ListaFiltro.AddItem (")  ")
                Else
                    ListaFiltro.AddItem ("OU ")
                End If
            End If
        End If
    Next SelListaDados
    DisplayFiltro
    ListaDados.Clear
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
End Sub
'*********************************************************************************************************************************
Private Sub CmdSobre_Click()
    HelpHtm = "F:\Integrado\Help\BI.Htm"
    FrmHelpHtm.Show
    Exit Sub
End Sub
'*********************************************************************************************************************************
Private Sub CmsStart_Click()
    FraTipo.Visible = True
End Sub
'*********************************************************************************************************************************
Private Sub CmdOk_KeyPress(KeyAscii As Integer)
    CmdOk_Click
End Sub
'*********************************************************************************************************************************
Private Sub CmdOk_Click()
    If TxtInicial = "" Or TxtFinal = "" Then
        MsgBox "Selecione campos inicial e final", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If UCase(SelGri) <> UCase(FiltroPrincipal) Then
        TestaFiltroPrincipal
    End If
    If ListaFiltro.ListCount <> 0 Then
        Okk = True
        If Left(ListaFiltro.List(ListaFiltro.ListCount - 1), 2) = "E " Then Okk = False
        If Okk = True Then ListaFiltro.AddItem Left("E  " + Space(100), 100) + Space(10) + "AND"
    End If
    '****************************************************************************************************************************
    Filtrar = True
    '****************************************************************************************************************************
    GeraFiltro
    DisplayFiltro
    ListaDados.Clear
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    TipFav = "  "
    ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
End Sub
Private Sub TestaFiltroPrincipal()
    '****************************************************************************************************************************
    FiltroPrincipalOk = False
    For A = 0 To ListaFiltro.ListCount - 1
        If Trim(UCase(Mid(ListaFiltro.List(A), 1, InStr(ListaFiltro.List(A), " ")))) = UCase(FiltroPrincipal) Then
            FiltroPrincipalOk = True
            Exit For
        End If
    Next A
    '****************************************************************************************************************************
    If FiltroPrincipalOk = False Then
        MsgBox "Preferecialmente Selecione o filtro " + Chr(13) + Chr(13) + MCenterSt(UCase(FiltroPrincipal), 40) + Chr(13) + Chr(13) + " para melhor performace ...", vbExclamation, "Atenção ..."
    End If
    '****************************************************************************************************************************
End Sub
Private Sub GeraFiltro()
    If SelMas = "" Then Exit Sub
    Cpo = UCase(SelGri)
    Comandolista = ""
    For A = 0 To 99
        If Cpo = UCase(CpoGri(A)) Then
            CpoTabela = CpoTabBase(A)
            Exit For
        End If
    Next A
    If Left(SelMas, 1) = "D" Then
        Inicial = MSqlDat(TxtInicial)
        Final = MSqlDat(TxtFinal)
    End If
    If Left(SelMas, 1) = "N" Then
        Inicial = MSqlNum(TxtInicial)
        Final = MSqlNum(TxtFinal)
    End If
    If Left(SelMas, 1) = "C" Then
        Inicial = MSqlStr(TxtInicial)
        Final = MSqlStr(TxtFinal)
    End If
    If Left(SelMas, 1) = "L" Then
        Inicial = MSqlStr(TxtInicial)
        Final = MSqlStr(TxtFinal)
    End If
    If Left(SelMas, 1) = "V" Then
        Inicial = MSqlNum(TxtInicial)
        Final = MSqlNum(TxtFinal)
    End If
    If Val(TipFav) = 0 Then TipFav = "  "
    If TxtParte = "" Then
        Comandolista = Comandolista + Left(Cpo + " entre  " + TxtInicial + " e " + TxtFinal + Space(100), 100)
        Comandolista = Comandolista + Left(TipFav + Space(10), 10)
        If TxtInicial <> "00/00/0000" And TxtFinal <> "00/00/0000" Then
            Comandolista = Comandolista + CpoTabela + " BETWEEN " + Inicial + " AND " + Final
        Else
            If TxtInicial = "00/00/0000" And TxtFinal = "00/00/0000" Then
                Comandolista = Comandolista + CpoTabela + " IS NULL "
            End If
            If TxtInicial = "00/00/0000" And TxtFinal <> "00/00/0000" Then
                Comandolista = Comandolista + "(" + CpoTabela + " IS NULL " + Inicial + " OR " + CpoTabela + " <= " + Final + ")"
            End If
            If TxtInicial <> "00/00/0000" And TxtFinal = "00/00/0000" Then
                Comandolista = Comandolista + "(" + CpoTabela + " >= " + Inicial + " OR " + CpoTabela + " IS NULL)"
            End If
        End If
        If Inicial <> "" And Final <> "" Then
            ListaFiltro.AddItem (Comandolista)
        End If
    Else
        Comandolista = Comandolista + Left(Cpo + " Parte de " + TxtParte + Space(100), 100)
        Comandolista = Comandolista + Left(TipFav + Space(10), 10)
        Comandolista = Comandolista + CpoTabela + " LIKE " + AspTip + "%" + TxtParte + "%" + AspTip
        If Inicial <> "" And Final <> "" Then
            ListaFiltro.AddItem (Comandolista)
        End If
    End If
End Sub
Private Sub DisplayFiltro()
    '****************************************************************************************************************************
    '********************************************* AJUSTANDO ********************************************************************
    '****************************************************************************************************************************
    Dim ListaOk(9999) As String
    LisOk = 0
    Ms = "": MsFav = "": MsSql = ""
    For A = 0 To ListaFiltro.ListCount - 1
        If Trim(ListaFiltro.List(A)) <> "" Then
            If Len(ListaFiltro.List(A)) <= 111 Then
                If Left(ListaFiltro.List(A), 3) = "(  " Then
                    Ms = Ms + "("
                    MsSql = MsSql + "("
                End If
                If Left(ListaFiltro.List(A), 3) = ")  " Then
                    ListaOk(LisOk - 1) = Left(Trim(Left(ListaOk(LisOk - 1), 100)) + ")" + Space(100), 100) + Mid(ListaOk(LisOk - 1), 101, 10) + Mid(ListaOk(LisOk - 1), 111) + ")"
                End If
                If Left(ListaFiltro.List(A), 3) = "E  " Then
                    Ms = Ms + "E "
                    MsSql = MsSql + "AND "
                End If
                If Left(ListaFiltro.List(A), 3) = "OU " Then
                    ListaOk(LisOk) = Left("OU " + Space(100), 100) + Space(10) + "OR "
                    Ms = "": MsFav = "": MsSql = ""
                    LisOk = LisOk + 1
                End If
            Else
                ListaOk(LisOk) = ListaFiltro.List(A)
                Ms = "": MsFav = "": MsSql = ""
                LisOk = LisOk + 1
            End If
        End If
    Next A
    If Ms <> "" Then
        ListaOk(LisOk) = Left(Ms + Space(100), 100) + Left(MsFav + Space(10), 10) + MsSql
        Ms = "": MsFav = "": MsSql = ""
        LisOk = LisOk + 1
    End If
    '****************************************************************************************************************************
    '********************************************* ANALISANDO DUPLOS ************************************************************
    '****************************************************************************************************************************
    For A = 0 To LisOk - 2
        If InStr(ListaOk(A), "entre") <> 0 And Right(Trim(Mid(ListaOk(A), 1, 100)), 1) <> ")" Then
            For B = A + 1 To LisOk - 1
                If InStr(ListaOk(B), "entre") <> 0 And Right(Trim(Mid(ListaOk(B), 1, 100)), 1) <> ")" Then
                    If Left(ListaOk(A), InStr(ListaOk(A), "entre")) = Left(ListaOk(B), InStr(ListaOk(B), "entre")) Then
                        ListaOk(A) = ListaOk(B)
                        ListaOk(B) = ""
                        If Left(ListaOk(B - 1), 2) = "E " Then ListaOk(B - 1) = ""
                    End If
                End If
            Next B
        End If
    Next A
    ListaFiltro.Clear
    For A = 0 To LisOk - 1
        If Len(ListaOk(A)) > 0 Then
            If A > 0 Then
                If ListaOk(A - 1) <> ListaOk(A) Then
                    ListaFiltro.AddItem (ListaOk(A))
                End If
            Else
                ListaFiltro.AddItem (ListaOk(A))
            End If
        End If
    Next A
    '****************************************************************************************************************************
    '********************************************* DISPLAY **********************************************************************
    '****************************************************************************************************************************
    ListaCampos.Selected(ListaCampos.ListIndex) = True
    '****************************************************************************************************************************
End Sub

Private Sub ListaFiltro_Click()
    If MVal(Mid(ListaFiltro.List(ListaFiltro.ListIndex), 101, 2)) = 0 Then
        LblPeriodo.Caption = "Per"
    Else
        LblPeriodo.Caption = Mid(ListaFiltro.List(ListaFiltro.ListIndex), 101, 2)
    End If
End Sub
Private Sub ListaFiltro_LostFocus()
    LblPeriodo = "Per"
End Sub
Private Sub ListaFiltro_DblClick()
    '****************************************************************************************************************************
    Filtrar = True
    '****************************************************************************************************************************
    A = ListaFiltro.ListCount
    ListaFiltro.RemoveItem (ListaFiltro.ListIndex)
    If A > ListaFiltro.ListCount - 1 Then
        ListaFiltro.ListIndex = ListaFiltro.ListCount - 1
    Else
        ListaFiltro.ListIndex = A
    End If
End Sub
Private Sub ListaFiltro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then ListaFiltro.Clear
End Sub
Private Sub ListaSort_DblClick()
    Dim Lista(99)
    Cpo = ListaSort
    AA = 0
    For A = 1 To ListaSort.ListCount
        If ListaSort.List(A - 1) <> Cpo Then
            AA = AA + 1
            Lista(AA) = ListaSort.List(A - 1)
        End If
    Next A
    ListaSort.Clear
    For A = 1 To AA
        ListaSort.AddItem Lista(A)
    Next A
End Sub
Private Sub ListaSort_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then ListaSort.Clear
End Sub
Private Sub CmdOrdem_Click()
    If ListaCampos = "" Then
        MsgBox "Selecione um campo", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    Dim Lista(99)
    Cpo = Trim(Mid(ListaCampos, 196, 25))
    Cpt = Trim(Mid(ListaCampos, 61, 135))
    For A = 0 To 99
        If UCase(Cpo) = UCase(CpoGri(A)) Then
            CpoTabela = CpoTab(A)
            Exit For
        End If
    Next A
    AA = 0
    For A = 1 To ListaSort.ListCount
        Cpp = ListaSort.List(A - 1)
        Cpp = Trim(Left(Cpp, InStr(Cpp, "[") - 1))
        If Cpp <> Cpo Then
            AA = AA + 1
            Lista(AA) = ListaSort.List(A - 1)
        End If
    Next A
    ListaSort.Clear
    For A = 1 To AA
        ListaSort.AddItem Lista(A)
    Next A
    ListaSort.AddItem Left(Cpo + " [A/Z]" + Space(60), 60) + Cpo
    '****************************************************************************************************************************
    '********************************************* DISPLAY **********************************************************************
    '****************************************************************************************************************************
    ListaCampos.Selected(ListaCampos.ListIndex) = True
    '****************************************************************************************************************************
End Sub
Private Sub CmdOrdemDes_Click()
    If ListaCampos = "" Then
        MsgBox "Selecione um campo", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    Dim Lista(99)
    Cpo = Trim(Mid(ListaCampos, 196, 25))
    Cpt = Trim(Mid(ListaCampos, 61, 135))
    AA = 0
    For A = 1 To ListaSort.ListCount
        Cpp = ListaSort.List(A - 1)
        Cpp = Trim(Left(Cpp, InStr(Cpp, "[") - 1))
        If Cpp <> Cpo Then
            AA = AA + 1
            Lista(AA) = ListaSort.List(A - 1)
        End If
    Next A
    ListaSort.Clear
    For A = 1 To AA
        ListaSort.AddItem Lista(A)
    Next A
    ListaSort.AddItem Left(Cpo + " [Z/A]" + Space(60), 60) + Cpo + " Desc"
    '****************************************************************************************************************************
    '********************************************* DISPLAY **********************************************************************
    '****************************************************************************************************************************
    ListaCampos.Selected(ListaCampos.ListIndex) = True
    '****************************************************************************************************************************
End Sub
Private Sub CmdX2_Click()
    DBGrid1.HeadFont.Size = DBGrid1.HeadFont.Size * 1.2
    DBGrid1.Font.Size = DBGrid1.Font.Size * 1.2
    For A = 0 To ListaCampos.ListCount - 1
        DBGrid1.Columns(GrdCol(A)).Width = DBGrid1.Columns(GrdCol(A)).Width * 1.2
    Next A
End Sub
Private Sub CmdD2_Click()
    DBGrid1.HeadFont.Size = DBGrid1.HeadFont.Size / 1.2
    DBGrid1.Font.Size = DBGrid1.Font.Size / 1.2
    For A = 0 To ListaCampos.ListCount - 1
        DBGrid1.Columns(GrdCol(A)).Width = DBGrid1.Columns(GrdCol(A)).Width / 1.2
    Next A
End Sub
Private Sub DBGrid1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdFiltrar.Visible = True Then
        DBGrid1.ToolTipText = "FILTRO DINÂMICO [Marcar e Clique Duplo]"
    End If
End Sub
Private Sub DBGrid1_Click()
    On Error GoTo 1000
    If DBGrid1.SelEndCol < 0 Then Exit Sub
    ListaCampos.ListIndex = ColSel(DBGrid1.SelEndCol)
    For A = 0 To ListaTotalDesc.ListCount - 1
        If Trim(Left(ListaTotalDesc.List(A), 25)) = UCase(Trim(Mid(ListaCampos, 196, 25))) Then GoTo 1000
    Next A
    '****************************************************************************************************************************
    If ListaTotalDesc.ListCount = 10 Then
        MsgBox "Máximo de 10 Filtros", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    Tam = Int(DBGrid1.Columns(DBGrid1.SelEndCol).Width / 80)
    If Tam < Len(DBGrid1.Columns(DBGrid1.SelEndCol).Caption) Then
        Tam = Len(DBGrid1.Columns(DBGrid1.SelEndCol).Caption)
    End If
    If Trim(Mid(ListaCampos, 31, 30)) <> "N" Then
        If ChkListaTotalDesc.Value = 0 Then
            ListaTotalDesc.AddItem ("  " + UCase(Left(Trim(Mid(ListaCampos, 196, 23)) + Space(23), 23)) + Left(Trim(Mid(ListaCampos, 61, 135)) + Space(135), 135) + CStr(Tam))
        Else
            ListaTotalDesc.AddItem ("+ " + UCase(Left(Trim(Mid(ListaCampos, 196, 23)) + Space(23), 23)) + Left(Trim(Mid(ListaCampos, 61, 135)) + Space(135), 135) + CStr(Tam))
        End If
    End If
1000
    ListaTotalDesc.Visible = True
   '****************************************************************************************************************************
    ListaCampos.ListIndex = ColSel(DBGrid1.Col)
    '****************************************************************************************************************************
    SelMas = Trim(Mid(ListaCampos, 31, 30))
    SelCpo = Trim(Mid(ListaCampos, 61, 135))
    SelGri = Trim(Mid(ListaCampos, 196, 25))
    '****************************************************************************************************************************
    ChkListaTotalDesc.Value = 0
End Sub
Private Sub DBGrid1_DblClick()
    On Error GoTo 1000
    If DBGrid1.Col < 0 Then Exit Sub
    Screen.MousePointer = vbHourglass
    ListaCampos.ListIndex = ColSel(DBGrid1.Col)
    SelMas = Trim(Mid(ListaCampos, 31, 30))
    SelCpo = Trim(Mid(ListaCampos, 61, 135))
    SelGri = Trim(Mid(ListaCampos, 196, 25))
    TxtInicial = DBGrid1.Columns(DBGrid1.Col)
    TxtFinal = DBGrid1.Columns(DBGrid1.Col)
    CmdOk_Click
    CmdFiltrar_Click
1000
    ListaDados.Clear
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    Screen.MousePointer = 0
End Sub
Private Sub DBGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
    If (KeyCode = vbKeyUp Or KeyCode = vbKeyDown Or KeyCode = vbKeyLeft Or KeyCode = vbKeyRight) And DBGrid1.SelEndCol >= 0 Then
        DBGrid1.SelEndCol = -1
    End If
End Sub
Private Sub CmdFiltrar_Click()
    '****************************************************************************************************************************
    If FiltroPrincipal = "" Then
       Screen.MousePointer = 0
       Exit Sub
    End If
    '****************************************************************************************************************************
    FiltroPrincipalOk = False
    For A = 0 To ListaFiltro.ListCount - 1
        If Trim(UCase(Mid(ListaFiltro.List(A), 1, InStr(ListaFiltro.List(A), " ")))) = UCase(FiltroPrincipal) Then
            FiltroPrincipalOk = True
            Exit For
        End If
    Next A
    '****************************************************************************************************************************
    If FiltroPrincipalOk = False Then
        Msg = MsgBox(UCase("O filtro principal [" + FiltroPrincipal + "] não foi selecionado ") + Chr(13) + Chr(13) + "      Deseja continuar a execução sem o mesmo ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção ...  ")
        If Msg = vbNo Then
            Screen.MousePointer = 0
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    Filtrar = False
    '****************************************************************************************************************************
    FraConsulta.Visible = True
    FraFavorito.Visible = False
    '****************************************************************************************************************************
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then OkDisp = True: Exit For
    Next A
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount = 0 Then
        MsgBox "Selecione no mínimo um filtro e uma classificação", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount <> 0 Then
        MsgBox "Selecione no mínimo um filtro", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If ListaFiltro.ListCount <> 0 And ListaSort.ListCount = 0 Then
        MsgBox "Selecione no mínimo uma classificação", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    OkDisp = False
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then OkDisp = True: Exit For
    Next A
    If OkDisp = False Then
        MsgBox "Selecione no mínimo um campo para ser exibido", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TestarExpressao = False Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Tempo = Timer
    '****************************************************************************************************************************
    SqlSel = " SELECT "
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then
            If Len(SqlSel) > 8 Then SqlSel = SqlSel + "," + Chr(13)
            SqlSel = SqlSel + " " + CpoTab(A) + " AS " + CpoGri(A)
        End If
    Next A
    SqlSel = UCase(SqlSel)
    '****************************************************************************************************************************
    If InStr(UCase(SqlSel + SqlVisao), "WHERE") = 0 Then
        SqlWhe = " WHERE "
    Else
        SqlWhe = " AND   "
    End If
    '****************************************************************************************************************************
    For A = 0 To ListaFiltro.ListCount - 1
        SqlBas = Mid(ListaFiltro.List(A), 111)
        SqlWhe = SqlWhe + " " + SqlBas
    Next A
    '****************************************************************************************************************************
    SqlOrd = " ORDER BY " + Chr(13)
    For A = 1 To ListaSort.ListCount
        If A <> 1 Then SqlOrd = SqlOrd + ", " + Chr(13)
        SqlOrd = SqlOrd + " " + Mid(ListaSort.List(A - 1), 61, 135)
    Next A
    '****************************************************************************************************************************
    SQL = UCase(SqlSel + SqlVisao + SqlWhe + SqlBotao + SqlOrd)
    '****************************************************************************************************************************
    On Error GoTo 2000
    SqlData = "SELECT * FROM (" + SQL + ") WHERE ROWNUM <= 13"
    SqlDataGeral = SQL
    Data1.RecordSource = SqlData
    Data1.Refresh
    '****************************************************************************************************************************
    TxtParte = ""
    TxtInicial = ""
    TxtFinal = ""
    '****************************************************************************************************************************
    Tempo = Timer - Tempo
    If DBGrid1.ApproxCount >= 13 Then
        Screen.MousePointer = 0
        Msg = MsgBox("Mostrar todos os registros ?", vbQuestion + vbYesNo, "Tempo de Execução ...  " + MHorHrs(Int(Tempo + 1)))
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            Data1.RecordSource = SqlDataGeral
            Data1.Refresh
        End If
        GoTo 1000
    End If
1000
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Exit Sub
2000
    Screen.MousePointer = 0
    MsgBox "Expressão  Inadequada - Verifique !!!", vbExclamation, "Atenção ..."
    ListaFiltro.SetFocus
    Exit Sub
End Sub
Private Sub CmdTexto_Click()
    Termometro.Visible = False
    If SqlDataGeral = "" Or Filtrar = True Then
        Me.Hide
        MsgBox "Click em filtrar para que seja exportado para planilha o arquivo ...", vbExclamation, "Atenção ..."
        Me.Show: DoEvents
        CmdFiltrar.SetFocus
       Exit Sub
    End If
    FraRel.Visible = True
End Sub
Private Sub CmdRelCancel_Click()
    FraRel.Visible = False
End Sub
Private Sub CmdRelOk_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Value = 0
    '****************************************************************************************************************************
    Termometro.Max = PSqlCount(SqlDataGeral)
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SqlDataGeral)
    '****************************************************************************************************************************
    '********************************************* TAMANHO MAIOR COLUNA *********************************************************
    '****************************************************************************************************************************
    Termometro.Visible = True
    '****************************************************************************************************************************
    Dim TamCol(999)
    TblCons.MoveFirst
    Linha = 0
    While Not (TblCons.EOF)
        ColTab = 0
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
                On Error GoTo 2000
                If Not (IsNull(TblCons(ColTab))) Then
                    On Error GoTo 0
                    If Left(CpoMas(A), 1) = "D" Then
                        Cpo = "##/##/####"
                    Else
                        If Left(CpoMas(A), 1) = "N" Or InStr(CpoTab(A), "FM999") <> 0 Then
                           Cpo = "##################"
                        Else
                           Cpo = TblCons(ColTab)
                        End If
                    End If
                End If
                If Len(Cpo) > TamCol(A) Then TamCol(A) = Len(Cpo)
                '****************************************************************************************************************************
                ColTab = ColTab + 1
                '****************************************************************************************************************************
            End If
        Next A
        Linha = Linha + 1
        If Linha = 50 Then GoTo 100
        TblCons.MoveNext
    Wend
100
    '****************************************************************************************************************************
    '********************************************* GRAVANDO ARQUIVO *************************************************************
    '****************************************************************************************************************************
    If OptRelTipo(0).Value = True Then
        On Error Resume Next
        Kill "C:\Linner\Bi.Txt"
        If ArquivExiste("C:\Linner\Bi.Txt") Then
           Me.Hide
           MsgBox "O arquivo C:\Linner\Bi.Txt está aberto ...", vbExclamation, "Atenção ..."
           Screen.MousePointer = 0
           Me.Show: DoEvents
           Exit Sub
        End If
        On Error GoTo 0
        Open "C:\Linner\Bi.Txt" For Output As #1
    End If
    If OptRelTipo(1).Value = True Then
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".BiTxtRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".BiTxtRel"
        SQL = SQL + " ("
        SQL = SQL + " Empresa   VARCHAR2(2),"
        SQL = SQL + " Sequencia VARCHAR2(10),"
        SQL = SQL + " Texto  VARCHAR2(4000))"
        SQL = SQL + " NOCACHE NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".BITxtTitRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".BITxtTitRel"
        SQL = SQL + " ("
        SQL = SQL + " Empresa  VARCHAR2(2),"
        SQL = SQL + " Texto  VARCHAR2(4000))"
        SQL = SQL + " NOCACHE NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptRelTipo(2).Value = True Then
        On Error Resume Next
        Kill "C:\Linner\Bi.Xls"
        If ArquivExiste("C:\Linner\Bi.Xls") Then
           Me.Hide
           MsgBox "O arquivo C:\Linner\Bi.Xls está aberto ...", vbExclamation, "Atenção ..."
           Screen.MousePointer = 0
           Me.Show: DoEvents
           Exit Sub
        End If
        On Error GoTo 0
        '****************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".BiXlsRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".BiXlsRel" + Chr(13)
        SQL = SQL + " ("
        For A = 1 To 99
            SQL = SQL + " Titulo" + MFormat(A, "##")
            SQL = SQL + " VARCHAR(255)," + Chr(13)
        Next A
        SQL = SQL + " Empresa   VARCHAR2(2))" + Chr(13)
        SQL = SQL + " NOCACHE NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DROP TABLE " + UsuarioOracle + ".BiXlsTitRel"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE TABLE " + UsuarioOracle + ".BiXlsTitRel" + Chr(13)
        SQL = SQL + " ("
        For A = 1 To 99
            SQL = SQL + " Titulo" + MFormat(A, "##")
            SQL = SQL + " VARCHAR(50)," + Chr(13)
        Next A
        SQL = SQL + " Empresa   VARCHAR2(2))" + Chr(13)
        SQL = SQL + " NOCACHE NOLOGGING"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If OptRelTipo(0).Value = True Then
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
                TmCl = TamCol(A) * (Int(DBGrid1.Columns(A).Width) / GrdTam(A))
                If (CpoMas(A) = "N" Or CpoMas(A) = "V") Then
                   Print #1, Right(Space(TmCl) + CStr(CpoDes(A)), TmCl) + " ";
                Else
                   Print #1, Left(CStr(CpoDes(A)) + Space(TmCl), TmCl) + " ";
                End If
            End If
        Next A
        Print #1,
    End If
    '****************************************************************************************************************************
    If OptRelTipo(1).Value = True Then
        SQL = " INSERT /*+ APPEND */ INTO " + UsuarioOracle + ".BITxtTitRel (Empresa,Texto)" + Chr(13)
        SQL = SQL + " VALUES (" + MSqlStr(TblWorkEmp("Empresa")) + "," + AspTip
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
                TmCl = TamCol(A) * (Int(DBGrid1.Columns(A).Width) / GrdTam(A))
                If Left(CpoMas(A), 1) <> "N" And InStr(CpoTab(A), "FM999") = 0 Then SQL = SQL + Left(CStr(CpoDes(A)) + Space(TmCl), TmCl) + " "
                If (Left(CpoMas(A), 1) = "N" Or InStr(CpoTab(A), "FM999") <> 0) Then SQL = SQL + Right(Space(TmCl) + CStr(CpoDes(A)), TmCl) + " "
            End If
        Next A
        SQL = SQL + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    If OptRelTipo(2).Value = True Then
        SQL = "INSERT /*+ APPEND */ INTO " + UsuarioOracle + ".BIXlsTitRel (" + Chr(13)
        Col = 0
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
                Col = Col + 1
                SQL = SQL + " Titulo" + MFormat(Col, "##") + "," + Chr(13)
            End If
        Next A
        For A = Col + 1 To 99
            SQL = SQL + " Titulo" + MFormat(A, "##") + "," + Chr(13)
        Next A
        SQL = SQL + " Empresa )" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        Col = 0
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
               Col = Col + 1
               SQL = SQL + MSqlStr(Left(Trim(CpoDes(A)), 50)) + "," + Chr(13)
            End If
        Next A
        For A = Col + 1 To 99
            SQL = SQL + MSqlStr("") + "," + Chr(13)
        Next A
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ")"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "INSERT /*+ APPEND */ INTO " + UsuarioOracle + ".BiXlsRel (" + Chr(13)
        Col = 0
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
                Col = Col + 1
                SQL = SQL + " Titulo" + MFormat(Col, "##") + "," + Chr(13)
            End If
        Next A
        SQL = SQL + " Empresa)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
               If CpoMas(A) = "V" Then
                  SQL = SQL + " " + CpoGri(A) + "," + Chr(13)
               End If
               If Left(CpoMas(A), 1) = "D" Then
                  SQL = SQL + " TO_CHAR(" + CpoGri(A) + ",'DD/MM/RRRR')" + "," + Chr(13)
               End If
               If CpoMas(A) = "N" Then
                  Decimais = Len(MRight(DBGrid1.Columns(A).NumberFormat, ","))
                  SQL = SQL + MSqlVar(CpoGri(A), Decimais) + "," + Chr(13)
               End If
               If Left(CpoMas(A), 1) = "C" Or CpoMas(A) = "L" Then
                  SQL = SQL + " SUBSTR(TRIM(" + CpoGri(A) + "),1, 255) ," + Chr(13)
               End If
            End If
        Next A
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " FROM (" + SqlDataGeral + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    Screen.MousePointer = 0
    If OptRelTipo(0).Value = True Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '****************************************************************************************************************************
            ColTab = 0
            '****************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '****************************************************************************************************************************
            For Loop_A = 0 To ListaCampos.ListCount - 1
                If ListaCampos.Selected(Loop_A) = True Then
                    Cpo = ""
                    If Not (IsNull(TblCons(ColTab))) Then
                        If Left(CpoMas(Loop_A), 1) = "D" Then
                            Cpo = MFormat(TblCons(ColTab), "##/##/####")
                            CpoLR = "L"
                        Else
                            Masc = DBGrid1.Columns(GrdCol(Loop_A)).NumberFormat
                            If InStr(Masc, "0,0") And CpoMas(Loop_A) = "N" Then
                                Cpo = MFormat(TblCons(ColTab), String(13, "9") + "#," + String(Len(MRight(Masc, ",")), "#"))
                                CpoLR = "R"
                            Else
                                Cpo = TblCons(ColTab)
                                CpoLR = "L"
                                If DBGrid1.Columns(GrdCol(Loop_A)).Alignment = dbgRight Then CpoLR = "R"
                            End If
                        End If
                    End If
                    TmCl = TamCol(Loop_A) * (Int(DBGrid1.Columns(Loop_A).Width) / GrdTam(Loop_A))
                    If CpoLR = "L" Then
                        Print #1, Left(CStr(Cpo) + Space(TmCl), TmCl) + " ";
                    Else
                        Print #1, Right(Space(TmCl) + CStr(Cpo), TmCl) + " ";
                    End If
                    '****************************************************************************************************************************
                    ColTab = ColTab + 1
                    '****************************************************************************************************************************
                End If
            Next Loop_A
            Print #1,
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        Close
        RetVal = Shell("NotePad C:\Linner\Bi.Txt", vbMaximizedFocus)
    End If
    If OptRelTipo(1).Value = True Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '****************************************************************************************************************************
            ColTab = 0
            '****************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '****************************************************************************************************************************
            For Loop_A = 0 To ListaCampos.ListCount - 1
                If Loop_A = 0 Then SQL = "INSERT /*+ APPEND */ INTO " + UsuarioOracle + ".BiTxtRel (Empresa,Sequencia,Texto) VALUES (" + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(MFormat(LngLinha, "##########")) + "," + AspTip
                If ListaCampos.Selected(Loop_A) = True Then
                    Cpo = ""
                    If Not (IsNull(TblCons(ColTab))) Then
                        If Left(CpoMas(Loop_A), 1) = "D" Then
                            Cpo = MFormat(TblCons(ColTab), "##/##/####")
                            CpoLR = "L"
                        Else
                            Masc = DBGrid1.Columns(GrdCol(Loop_A)).NumberFormat
                            If InStr(Masc, "0,0") And CpoMas(Loop_A) = "N" Then
                                Cpo = MFormat(TblCons(ColTab), String(13, "9") + "#," + String(Len(MRight(Masc, ",")), "#"))
                                CpoLR = "R"
                            Else
                                Cpo = TblCons(ColTab)
                                CpoLR = "L"
                                If DBGrid1.Columns(GrdCol(Loop_A)).Alignment = dbgRight Then CpoLR = "R"
                            End If
                        End If
                    End If
                    TmCl = TamCol(Loop_A) * (Int(DBGrid1.Columns(Loop_A).Width) / GrdTam(Loop_A))
                    If CpoLR = "L" Then
                        SQL = SQL + Left(CStr(Cpo) + Space(TmCl), TmCl) + " "
                    Else
                        SQL = SQL + Right(Space(TmCl) + CStr(Cpo), TmCl) + " "
                    End If
                    '****************************************************************************************************************************
                    ColTab = ColTab + 1
                    '****************************************************************************************************************************
                End If
            Next Loop_A
            SQL = SQL + AspTip + ")"
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "BiTxtRel.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = Me.Caption
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If OptRelTipo(2).Value = True Then
        Screen.MousePointer = vbHourglass
        ImprimirXls.Reset
        ImprimirXls.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        ImprimirXls.Destination = crptToFile
        ImprimirXls.PrintFileName = "C:\Linner\BI.Xls"
        ImprimirXls.PrintFileType = crptExcel50
        ImprimirXls.ReportFileName = CaminhoRelatorio + "BiXlsRel.Rpt"
        ImprimirXls.WindowTitle = Me.Caption
        ImprimirXls.Action = 1
        Screen.MousePointer = 0
        RetVal = Shell("Explorer.Exe C:\Linner\Bi.Xls", vbMaximizedFocus)
    End If
1000
    Close
    Screen.MousePointer = 0
    FraRel.Visible = False
    Filtrar = True
    Exit Sub
2000
    If Err = 3265 Then
        Screen.MousePointer = 0
        MsgBox "Verifique se o Filtro foi Processado ...", vbExclamation, "Atenção ..."
        FraRel.Visible = False
        Exit Sub
    End If
End Sub
Private Sub Favoritos()
    If FavoritoOk = False Then
       FavoritoOk = True
       ListaFavorito_KeyPress (27)
       Exit Sub
    End If
    '****************************************************************************************************************************
    TimerPeriodo.Enabled = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
    FraConsulta.Visible = False
    FraFavorito.Visible = True
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT TABLE_NAME  FROM ALL_TABLES WHERE OWNER  = " + AspTip + CaminhoOracle + AspTip + " AND TABLE_NAME = " + AspTip + UCase("BI") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = " CREATE TABLE  " + CaminhoOracle + "." + UCase("BI")
        SQL = SQL + " ("
        SQL = SQL + " Empresa VARCHAR2(2) ,"
        For A = 1 To 10
            SQL = SQL + "Grupo" + Right("00" + CStr(A), 2) + " VARCHAR2(255) "
            SQL = SQL + ","
        Next A
        For A = 1 To 10
            SQL = SQL + "Valor" + Right("00" + CStr(A), 2) + " NUMBER(16,4) "
            If A <> 10 Then SQL = SQL + ","
        Next A
        SQL = SQL + ")"
        SQL = UCase(SQL)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE PUBLIC SYNONYM " + UCase("BI") + " FOR " + CaminhoOracle + "." + UCase("BI")
        SQL = UCase(SQL)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT TABLE_NAME  FROM ALL_TABLES WHERE OWNER  = " + AspTip + CaminhoOracle + AspTip + " AND TABLE_NAME = " + AspTip + UCase("BIDesc") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = " CREATE TABLE  " + CaminhoOracle + "." + UCase("BIDesc")
        SQL = SQL + " ("
        SQL = SQL + " Empresa VARCHAR2(2) ,"
        For A = 0 To 10
            SQL = SQL + "Desc" + Right("00" + CStr(A), 2) + " VARCHAR2(255) "
            If A <> 10 Then SQL = SQL + ","
        Next A
        SQL = SQL + ")"
        SQL = UCase(SQL)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " CREATE PUBLIC SYNONYM " + UCase("BIDesc") + " FOR " + CaminhoOracle + "." + UCase("BIDesc")
        SQL = UCase(SQL)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + UsuarioOracle + ".BIRel"
    SQL = SQL + "(Empresa,"
    For A = 1 To 10
        SQL = SQL + "GRUPO" + Right("00" + CStr(A), 2)
        SQL = SQL + ","
    Next A
    For A = 1 To 10
        SQL = SQL + "Valor" + Right("00" + CStr(A), 2)
        If A <> 10 Then SQL = SQL + ","
    Next A
    SQL = SQL + ")"
    SQL = SQL + " VALUES (" + AspTip + "01" + AspTip + ","
    '****************************************************************************************************************************
    SQL = " SELECT * FROM BIFavorito" + Chr(13)
    SQL = SQL + " WHERE Tipo = " + MSqlStr("0") + Chr(13)
    SQL = SQL + " AND   Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    SQL = SQL + " AND   Formulario = " + MSqlStr(Formulario)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    ListaFavorito.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaFavorito.AddItem Left(TblCons("Dados") + Space(200), 200) + TblCons("Registro")
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    Screen.MousePointer = 0
    If ListaFavorito.ListCount = 0 Then
        FraConsulta.Visible = True
        FraFavorito.Visible = False
        Exit Sub
    End If
    Me.Show
    DoEvents
    ListaFavorito.SetFocus
    ListaFavorito.ListIndex = 0
End Sub
 Private Sub CmdFavorito_Click()
    Me.Caption = Titulo
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount = 0 Then
        Favoritos
        GoTo 2000
    End If
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount <> 0 Then
        GoTo 2000
    End If
    If ListaFiltro.ListCount <> 0 And ListaSort.ListCount = 0 Then
        GoTo 2000
    End If
    OkDisp = False
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then OkDisp = True: Exit For
    Next A
    If OkDisp = False Then
        GoTo 1000
    End If
    GoTo 2000
1000
    Msg = MsgBox("Os filtros para esta consulta não está completo" + Chr(13) + Chr(13) + "Anular os filtros desta consulta e seleionar outro favorito ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção  !!!")
    If Msg = vbYes Then
        Favoritos
        Exit Sub
    Else
        CmdFiltrar_Click
        Exit Sub
    End If
2000
    FraConsulta.Visible = False
    FraFavorito.Visible = True
    If ListaFiltro.ListCount = 0 Then
       Exit Sub
    End If
    FraFavoritoGravar.Visible = True
    TxtFavorito.SetFocus
End Sub
Private Sub GravarFavoritos()
    FraFavoritoGravar.Visible = False
    NomFav = TxtFavorito
    If Trim(NomFav) = "" Then GoTo 1000
    OkDisp = False
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then OkDisp = True: Exit For
    Next A
    If OkDisp = False Then
        Favoritos
        Exit Sub
    End If
    Dim Max(9999) As Boolean
    For A = 1 To 9999: Max(A) = False: Next A
        SQL = " SELECT * FROM BIFavorito" + Chr(13)
        SQL = SQL + " WHERE Tipo = " + MSqlStr("0") + Chr(13)
        SQL = SQL + " AND   Formulario = " + MSqlStr(Formulario)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        ListaFavorito.Clear
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Max(Val(TblCons("Registro"))) = True
                TblCons.MoveNext
            Wend
            Set TblCons = Nothing
        End If
        For A = 1 To 9999
            If Max(A) = False Then Exit For
        Next A
        RegFav = A
        '************************************************************************************************************************
        '***************************************** FIXO/PERSONALIZADO ***********************************************************
        '************************************************************************************************************************
        Personal = False
        For A = 1 To ListaFiltro.ListCount
            If Val(Mid(ListaFiltro.List(A - 1), 101, 2)) <> 0 Then Personal = True
        Next A
        If Personal = False Then NomFav = Left(NomFav + Space(75), 75) + " FIXO"
        If Personal = True Then NomFav = Left(NomFav + Space(75), 75) + " PERSONALIZADO"
        '************************************************************************************************************************
        If Val(RegFav) = 10000 Then RegFav = 1
        MascTip = "####": MascCpo = RegFav: Mascara: RegFav = MascRet
        '************************************************************************************************************************
        '***************************************** EXCLUIR **********************************************************************
        '************************************************************************************************************************
        SQL = " DELETE BIFavorito " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Registro = " + MSqlStr(RegFav) + Chr(13)
        SQL = SQL + " AND   Formulario = " + MSqlStr(Formulario)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** OPCAOFAV**********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO BIFavorito (" + Chr(13)
        SQL = SQL + " Registro, " + Chr(13)
        SQL = SQL + " Formulario, " + Chr(13)
        SQL = SQL + " Tipo, " + Chr(13)
        SQL = SQL + " Dados, " + Chr(13)
        SQL = SQL + " Sequencia, " + Chr(13)
        SQL = SQL + " Periodo, " + Chr(13)
        SQL = SQL + " Usuario) " + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
        SQL = SQL + MSqlStr(RegFav) + " ," + Chr(13)
        SQL = SQL + MSqlStr(Formulario) + " ," + Chr(13)
        SQL = SQL + MSqlStr("*") + " ," + Chr(13)
        For A = 0 To 99
            If OptTipo(A).Value = True Then
                SQL = SQL + MSqlStr(A) + " ," + Chr(13)
                Exit For
            End If
        Next A
        SQL = SQL + "0" + " ," + Chr(13)
        SQL = SQL + MSqlStr("  ") + " ," + Chr(13)
        SQL = SQL + MSqlStr(UsuarioOracle) + " )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** NOMFAV ***********************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO BIFavorito (" + Chr(13)
        SQL = SQL + " Registro, " + Chr(13)
        SQL = SQL + " Formulario, " + Chr(13)
        SQL = SQL + " Tipo, " + Chr(13)
        SQL = SQL + " Dados, " + Chr(13)
        SQL = SQL + " Sequencia, " + Chr(13)
        SQL = SQL + " Periodo, " + Chr(13)
        SQL = SQL + " Usuario) " + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
        SQL = SQL + MSqlStr(RegFav) + " ," + Chr(13)
        SQL = SQL + MSqlStr(Formulario) + " ," + Chr(13)
        SQL = SQL + MSqlStr("0") + " ," + Chr(13)
        SQL = SQL + MSqlStr(NomFav) + " ," + Chr(13)
        SQL = SQL + "0" + " ," + Chr(13)
        SQL = SQL + MSqlStr("  ") + " ," + Chr(13)
        SQL = SQL + MSqlStr(UsuarioOracle) + " )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** LISTACAMPOS ******************************************************************
        '************************************************************************************************************************
        For A = 0 To ListaCampos.ListCount - 1
            If ListaCampos.Selected(A) = True Then
                SQL = " INSERT INTO BIFavorito (" + Chr(13)
                SQL = SQL + " Registro, " + Chr(13)
                SQL = SQL + " Formulario, " + Chr(13)
                SQL = SQL + " Tipo, " + Chr(13)
                SQL = SQL + " Dados, " + Chr(13)
                SQL = SQL + " Sequencia, " + Chr(13)
                SQL = SQL + " Periodo, " + Chr(13)
                SQL = SQL + " Usuario) " + Chr(13)
                SQL = SQL + " VALUES( " + Chr(13)
                SQL = SQL + MSqlStr(RegFav) + " ," + Chr(13)
                SQL = SQL + MSqlStr(Formulario) + " ," + Chr(13)
                SQL = SQL + MSqlStr("1") + " ," + Chr(13)
                SQL = SQL + AspTip + CStr(A) + AspTip + " ," + Chr(13)
                SQL = SQL + "0" + " ," + Chr(13)
                SQL = SQL + MSqlStr("  ") + " ," + Chr(13)
                SQL = SQL + MSqlStr(UsuarioOracle) + " )"
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
        '************************************************************************************************************************
        '***************************************** LISTASORT ********************************************************************
        '************************************************************************************************************************
        For A = 0 To ListaSort.ListCount - 1
            SQL = " INSERT INTO BIFavorito (" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " Formulario, " + Chr(13)
            SQL = SQL + " Tipo, " + Chr(13)
            SQL = SQL + " Dados, " + Chr(13)
            SQL = SQL + " Sequencia, " + Chr(13)
            SQL = SQL + " Periodo, " + Chr(13)
            SQL = SQL + " Usuario) " + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(RegFav) + " ," + Chr(13)
            SQL = SQL + MSqlStr(Formulario) + " ," + Chr(13)
            SQL = SQL + MSqlStr("2") + " ," + Chr(13)
            SQL = SQL + AspTip + ListaSort.List(A) + AspTip + " ," + Chr(13)
            SQL = SQL + "0" + " ," + Chr(13)
            SQL = SQL + MSqlStr("  ") + " ," + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + " )"
            AbreTabela.SqlSELECT (SQL)
        Next A
        '************************************************************************************************************************
        '***************************************** LISTAFILTRO ******************************************************************
        '************************************************************************************************************************
        For A = 0 To ListaFiltro.ListCount - 1
            SQL = " INSERT INTO BIFavorito (" + Chr(13)
            SQL = SQL + " Registro, " + Chr(13)
            SQL = SQL + " Formulario, " + Chr(13)
            SQL = SQL + " Tipo, " + Chr(13)
            SQL = SQL + " Dados, " + Chr(13)
            SQL = SQL + " Sequencia, " + Chr(13)
            SQL = SQL + " Periodo, " + Chr(13)
            SQL = SQL + " Usuario) " + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(RegFav) + " ," + Chr(13)
            SQL = SQL + MSqlStr(Formulario) + " ," + Chr(13)
            SQL = SQL + MSqlStr("3") + " ," + Chr(13)
            Cpo = Left(ListaFiltro.List(A), 100) + Space(10) + Mid(ListaFiltro.List(A), 110)
            SQL = SQL + MSqlStr(Replace(Cpo, "'", "AspTip")) + " ,"
            SQL = SQL + MSqlNum(A) + " ," + Chr(13)
            Cpo = Trim(Mid(ListaFiltro.List(A), 101, 2))
            SQL = SQL + MSqlStr(Cpo) + " ," + Chr(13)
            SQL = SQL + MSqlStr(UsuarioOracle) + " )"
            AbreTabela.SqlSELECT (SQL)
        Next A
1000
        Favoritos
        TxtInicial = ""
        TxtFinal = ""
        TxtParte = ""
        ListaSort.Clear
        ListaFiltro.Clear
        ListaDados.Clear
        For A = 0 To ListaCampos.ListCount - 1
            ListaCampos.Selected(A) = False
        Next A
End Sub
Private Sub ListaFavorito_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 27 Then
        KeyAscii = 0
        FraConsulta.Visible = True
        FraFavorito.Visible = False
        RegFav = ""
        NomFav = ""
        TxtFavorito = ""
    End If
    If KeyAscii = 13 Then
        KeyAscii = 0
        ListaFavorito_DblClick
    End If
End Sub
Private Sub ListaFavorito_Click()
    RegFav = Right(ListaFavorito, 4)
    NomFav = Left(ListaFavorito, 100)
    TxtFavorito = Left(NomFav, 76)
    ExistOk = True
End Sub
Private Sub ListaFavorito_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        Msg = MsgBox("Confirme a exclusão desta consulta dos FAVORITOS ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção ...")
        If Msg = vbYes Then
            '********************************************************************************************************************
            '************************************* EXCLUIR **********************************************************************
            '********************************************************************************************************************
            SQL = "DELETE BIFavorito " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(RegFav) + Chr(13)
            SQL = SQL + " AND   Formulario = " + MSqlStr(Formulario)
            AbreTabela.SqlSELECT (SQL)
            Favoritos
        End If
    End If
End Sub
Private Sub ListaFavorito_DblClick()
    FraConsulta.Visible = True
    FraFavorito.Visible = False
    '****************************************************************************************************************************
    DoEvents
    Screen.MousePointer = vbHourglass
    Dim Dados As String
    'Zerando Listas
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 0 To ListaCampos.ListCount - 1
        ListaCampos.Selected(A) = False
    Next A
    ListaSort.Clear
    ListaFiltro.Clear
    '****************************************************************************************************************************
    On Error GoTo 2000
    '****************************************************************************************************************************
    Ac = 0
    '****************************************************************************************************************************
    SQL = "SELECT * FROM BIFavorito" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegFav) + Chr(13)
    SQL = SQL + " AND   Formulario = " + MSqlStr(Formulario)
    SQL = SQL + " AND   Dados IS NOT NULL" + Chr(13)
    SQL = SQL + " ORDER BY Tipo , Sequencia"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If TblCons("Tipo") = "*" Then
                OptTipo(Val(TblCons("Dados"))) = True
                Data1.RecordSource = "SELECT 1 FROM DUAL"
                Data1.Refresh
                Tabela
                '****************************************************************************************************************************
                On Error GoTo 1000
                For A = 0 To 99
                    If A > 0 Then DBGrid1.Columns(A).Visible = False
                    GrdTam(A) = Int(DBGrid1.Columns(A).Width)
                Next A
1000
                '****************************************************************************************************************************
                ListaCamposTotais.Selected(0) = True
                ListaCampos.Selected(0) = True
                FraTipo.Visible = False
                ColunaObrigatoria
            End If
            If TblCons("Tipo") = "1" Then
                ListaCampos.Selected((TblCons("Dados"))) = True
            End If
            If TblCons("Tipo") = "2" Then
                ListaSort.AddItem TblCons("Dados")
            End If
            If TblCons("Tipo") = "3" Then
                '****************************************************************************************************************
                '********************************* PERSONALIZADO ****************************************************************
                '****************************************************************************************************************
                If MVal(TblCons("Periodo")) > 0 Then
                    SelMas = "D##/##/####"
                    SelGri = MLeft(TblCons("Dados"), " ")
                    TipFav = TblCons("Periodo")
                    AnalisarPeriodo
                    GeraFiltro
                Else
                    ListaFiltro.AddItem (Replace(TblCons("Dados"), "AspTip", "'"))
                End If
            End If
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
2000
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
    FraConsulta.Visible = True
    FraFavorito.Visible = False
    FraFavoritoGravar.Visible = False
    TxtInicial = ""
    TxtFinal = ""
    TxtParte = ""
    ListaCampos.ListIndex = 0
    CmdFiltrar_Click
End Sub
Private Sub TxtFavorito_GotFocus()
    TxtFavorito.SelStart = 0
    TxtFavorito.SelLength = Len(TxtFavorito)
    TxtFavorito.BackColor = &H80000016
End Sub
Private Sub TxtFavorito_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then
        KeyAscii = 0
        ExistOk = False
        For A = 0 To ListaFavorito.ListCount - 1
            If Trim(Left(ListaFavorito.List(A), 76)) = Trim(TxtFavorito) Then
                ExistOk = True
                RegFav = Right(ListaFavorito.List(A), 4)
                Exit For
            End If
        Next A
        If ExistOk = True Then
            Me.Hide
            Msg = MsgBox("Já existe um ou mais FAVORITOS com o Nome" + Chr(13) + Chr(13) + MCenterSt(Trim(TxtFavorito), 60) + Chr(13) + Chr(13) + Chr(13) + "Substituir o existente por esta NOVA Consulta ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção ...")
            If Msg = vbYes Then
                '****************************************************************************************************************
                '********************************* EXCLUIR **********************************************************************
                '****************************************************************************************************************
                SQL = " DELETE BIFavorito" + Chr(13)
                SQL = SQL + " WHERE Registro = " + MSqlStr(RegFav) + Chr(13)
                SQL = SQL + " AND   Formulario = " + MSqlStr(Formulario)
                AbreTabela.SqlSELECT (SQL)
            End If
            Me.Show
            DoEvents
        End If
        GravarFavoritos
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        Msg = MsgBox("Sair do módulo de consultas sem atualizar Favoritos ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção  !!!")
        If Msg = vbYes Then
            Unload Me
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** PERIODO **********************************************************************
'*********************************************************************************************************************************
Private Sub LblPeriodo_Click()
    FraPeriodo.Visible = True
    TimerPeriodo.Enabled = True
End Sub
Private Sub TxtPeriodo_Click()
    FraPeriodo.Visible = False
End Sub
Private Sub TimerPeriodo_Timer()
    FraPeriodo.Visible = False
    TimerPeriodo.Enabled = False
End Sub
Private Sub AnalisarPeriodo()
    PeriodoInicial = TxtInicial
    PeriodoFinal = TxtFinal
    PeriodoAnalise = Val(TipFav)
    Periodo
    TxtInicial = PeriodoInicial
    TxtFinal = PeriodoFinal
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
End Sub
Private Sub Timer1Combo_Timer()
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
    FraConsulta.Visible = True
End Sub
Private Sub Timer2Combo_Timer()
    ComboPeriodo.Visible = False
    Timer1Combo.Enabled = False
    Timer2Combo.Enabled = False
    FraConsulta.Visible = True
End Sub
Private Sub ListaCamposTotais_Click()
    Qtd = 0
    For A = 0 To ListaCamposTotais.ListCount - 1
        If ListaCamposTotais.Selected(A) = True Then
            Qtd = Qtd + 1
            If Qtd > 10 Then
                ListaCamposTotais.Selected(A) = False
                MsgBox "Máximo de 10 Colunas", vbExclamation, "Atenção ..."
            End If
        End If
    Next A
End Sub
Private Sub CmdColTotal_Click()
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount = 0 Then
        MsgBox "Selecione no mínimo um filtro e uma classificação", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount <> 0 Then
        MsgBox "Selecione no mínimo um filtro", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If ListaFiltro.ListCount <> 0 And ListaSort.ListCount = 0 Then
        MsgBox "Selecione no mínimo uma classificação", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    OkDisp = False
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then OkDisp = True: Exit For
    Next A
    If OkDisp = False Then
        MsgBox "Selecione no mínimo um campo para ser exibido", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    If ListaCamposTotais.ListCount = 0 Then
        MsgBox "Selecione uma coluna para totalizar com um click simples no topo do Grid", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If TestarExpressao = False Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    FraTotal.Visible = True
    FraConsulta.Visible = False
    DoEvents
    '****************************************************************************************************************************
    For A = 0 To ListaCamposTotais.ListCount - 1
        If ListaCamposTotais.Selected(A) = True Then GoTo 1000
    Next A
    MsgBox "Selecione no mínimo um campo de totais", vbExclamation, "Atenção ..."
    Exit Sub
1000
    TxtFraTotalDisp = ""
    For A = 1 To ListaFiltro.ListCount
        TxtFraTotalDisp = TxtFraTotalDisp + Mid(ListaFiltro.List(A - 1), 1, 110) + vbCrLf
    Next A
    '****************************************************************************************************************************
    SqlSel = " SELECT "
    '****************************************************************************************************************************
    For A = 0 To ListaCamposTotais.ListCount - 1
        If ListaCamposTotais.Selected(A) = True Then
            SelCpo = Trim(Mid(ListaCamposTotais.List(A), 61, 135))
            SelGri = Trim(Mid(ListaCamposTotais.List(A), 196, 25))
            If Len(SqlSel) > 8 Then SqlSel = SqlSel + "," + Chr(13)
            SqlSel = SqlSel + " SUM(" + SelCpo + ") AS " + SelGri
        End If
    Next A
    '****************************************************************************************************************************
    If InStr(UCase(SqlSel + SqlVisao), "WHERE") = 0 Then
        SqlWhe = " WHERE "
    Else
        SqlWhe = " AND   "
    End If
    For A = 1 To ListaFiltro.ListCount
        SqlBas = Mid(ListaFiltro.List(A - 1), 111)
        SqlWhe = SqlWhe + " " + SqlBas
    Next A
    '****************************************************************************************************************************
    SQL = SqlSel + SqlVisao + SqlWhe + SqlBotao
    '****************************************************************************************************************************
    SqlSel = UCase(SqlSel)
    Set TblTotal = AbreTabela.SqlSELECT(SQL)
    TxtFraTotal = ""
    For A = 0 To ListaCamposTotais.ListCount - 1
        If ListaCamposTotais.Selected(A) = True Then
            SelCpo = Trim(Mid(ListaCamposTotais.List(A), 61, 135))
            SelGri = Trim(Mid(ListaCamposTotais.List(A), 196, 25))
            MascTip = "99.999.999.99#,##": MascCpo = MVal(TblTotal(SelGri)): Mascara
            TxtFraTotal = TxtFraTotal + "   " + Left(SelGri + Space(35), 35) + MascRet + vbCrLf
        End If
    Next A
    Set TblTotal = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub CmdFraTotal_Click()
    '****************************************************************************************************************************
    FraTotal.Visible = False
    FraConsulta.Visible = True
    '****************************************************************************************************************************
End Sub
Private Sub CmdTotais_Click()
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount = 0 Then
        MsgBox "Selecione no mínimo um filtro e uma classificação", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If ListaFiltro.ListCount = 0 And ListaSort.ListCount <> 0 Then
        MsgBox "Selecione no mínimo um filtro", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    If ListaFiltro.ListCount <> 0 And ListaSort.ListCount = 0 Then
        MsgBox "Selecione no mínimo uma classificação", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    OkDisp = False
    For A = 0 To ListaCampos.ListCount - 1
        If ListaCampos.Selected(A) = True Then OkDisp = True: Exit For
    Next A
    If OkDisp = False Then
        MsgBox "Selecione no mínimo um campo para ser exibido", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If ListaTotalDesc.ListCount = 0 Then
        MsgBox "Selecione uma coluna para totalizar na" + Chr(13) + Chr(13) + "        LISTA DE CAMPOS TOTAIS", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TestarExpressao = False Then Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    For A = 0 To ListaCamposTotais.ListCount - 1
        If ListaCamposTotais.Selected(A) = True Then GoTo 1000
    Next A
    MsgBox "Selecione no mínimo um campo de totais", vbExclamation, "Atenção ..."
    Exit Sub
1000
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Excluindo a Tabela BI ..."
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".BIRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".BIDescRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Criando a Tabela BI ..."
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".BIDescRel AS SELECT * FROM BIDesc WHERE Empresa = " + AspTip + "00" + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".BIRel AS SELECT * FROM BI WHERE Empresa = " + AspTip + "00" + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Limpando a Tabela BI ..."
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE " + UsuarioOracle + ".BIDescRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE " + UsuarioOracle + ".BIRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Carregando a Tabela BI ..."
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Grupos = ListaTotalDesc.ListCount
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Dim GrupoOk As Integer
    Dim GrupoSelCpo(10) As String
    Dim GrupoSelGri(10) As String
    GrupoOk = 0
    For A = 0 To Grupos - 1
        SelCpo = Trim(Mid(ListaTotalDesc.List(A), 26, 135))
        SelGri = Trim(Mid(ListaTotalDesc.List(A), 1, 25))
        If Left(SelGri, 1) <> "+" Then
            GrupoOk = GrupoOk + 1
            GrupoSelCpo(GrupoOk) = SelCpo
            GrupoSelGri(GrupoOk) = SelGri
        Else
            GrupoSelCpo(GrupoOk) = GrupoSelCpo(GrupoOk) + "||" + AspTip + " " + AspTip + "||" + SelCpo
        End If
    Next A
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "INSERT INTO " + UsuarioOracle + ".BIDescRel"
    SQL = SQL + "(Empresa,"
    For A = 0 To 10
        SQL = SQL + "DESC" + Right("00" + CStr(A), 2)
        If A <> 10 Then SQL = SQL + ","
    Next A
    SQL = SQL + ")"
    SQL = SQL + " VALUES (" + AspTip + "01" + AspTip + ","
    SQL = SQL + AspTip + Trim(UCase(GrupoSelGri(GrupoOk))) + AspTip + ","
    Qtd = 0
    For A = 0 To ListaCamposTotais.ListCount - 1
        If ListaCamposTotais.Selected(A) = True Then
            SelGri = Trim(Mid(ListaCamposTotais.List(A), 196, 25))
            SQL = SQL + AspTip + UCase(SelGri) + AspTip
            If A <> 10 Then SQL = SQL + ","
            Qtd = Qtd + 1
        End If
    Next A
    For A = Qtd + 1 To 10
        SQL = SQL + AspTip + "" + AspTip
        If A <> 10 Then SQL = SQL + ","
    Next A
    SQL = SQL + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlSel = " SELECT "
    '****************************************************************************************************************************
    SqlGru = ""
    For A = 1 To GrupoOk
        If Len(SqlSel) > 8 Then SqlSel = SqlSel + "," + Chr(13): SqlGru = SqlGru + "," + Chr(13):
        SqlSel = SqlSel + GrupoSelCpo(A) + " AS " + GrupoSelGri(A)
        SqlGru = SqlGru + GrupoSelCpo(A)
    Next A
    For A = 0 To ListaCamposTotais.ListCount - 1
        If ListaCamposTotais.Selected(A) = True Then
            SelCpo = Trim(Mid(ListaCamposTotais.List(A), 61, 135))
            SelGri = Trim(Mid(ListaCamposTotais.List(A), 196, 25))
            If Len(SqlSel) > 8 Then SqlSel = SqlSel + "," + Chr(13)
            SqlSel = SqlSel + " SUM(" + SelCpo + ") AS " + SelGri
        End If
    Next A
    SqlSel = UCase(SqlSel)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlOrd = " GROUP BY " + SqlGru
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If InStr(UCase(SqlSel + SqlVisao), "WHERE") = 0 Then
        SqlWhe = " WHERE "
    Else
        SqlWhe = " AND   "
    End If
    '****************************************************************************************************************************
    For A = 1 To ListaFiltro.ListCount
        SqlBas = Mid(ListaFiltro.List(A - 1), 111)
        If A = 1 And ListaFiltro.ListCount > 1 Then
            SqlBas = Replace(SqlBas, "AND{", "AND((")
            SqlBas = Replace(SqlBas, "OR{", "OR((")
        End If
        SqlWhe = SqlWhe + " " + SqlBas
        If A = ListaFiltro.ListCount And ListaFiltro.ListCount > 1 Then
            SqlWhe = SqlWhe + ")"
        End If
        SqlWhe = SqlWhe + Chr(13)
    Next A
    SqlWhe = Replace(SqlWhe, "{", "(")
    SqlWhe = Replace(SqlWhe, "}", ")")
    Ab = MOcor(SqlWhe, "(")
    Fe = MOcor(SqlWhe, ")")
    If Ab < Fe Then SqlWhe = " AND (" + SqlWhe
    If Ab > Fe Then SqlWhe = SqlWhe + ")"
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = SqlSel + SqlVisao + SqlWhe + SqlBotao + SqlOrd
    SQL = Replace(SQL, "AND ( AND", "AND (")
    SQL = Replace(SQL, "AND( AND", "AND (")
    SQL = Replace(SQL, "AND (AND", "AND (")
    SQL = Replace(SQL, "AND(AND", "AND (")
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Set TblTotal = AbreTabela.SqlSELECT(SQL)
    If Not (TblTotal.EOF) Then
        TblTotal.MoveFirst
        While Not (TblTotal.EOF)
            SQL = "INSERT INTO " + UsuarioOracle + ".BIRel"
            SQL = SQL + "(Empresa,"
            For A = 1 To 10
                SQL = SQL + "GRUPO" + Right("00" + CStr(A), 2)
                SQL = SQL + ","
            Next A
            For A = 1 To 10
                SQL = SQL + "Valor" + Right("00" + CStr(A), 2)
                If A <> 10 Then SQL = SQL + ","
            Next A
            SQL = SQL + ")"
            SQL = SQL + " VALUES (" + AspTip + "01" + AspTip + ","
            For A = 1 To GrupoOk
                SelGri = Trim(GrupoSelGri(A))
                DataOk = False
                For Ax = 0 To ListaCampos.ListCount - 1
                    PosIni = MOcor_Pos(CpoPdr(Ax), "[", 4)
                    PosFim = MOcor_Pos(CpoPdr(Ax), "]", 4)
                    If "[" + UCase(SelGri) + "]" = UCase(Replace((Mid(CpoPdr(Ax), PosIni, PosFim - PosIni + 1)), " ", "")) Then
                        PosIni = MOcor_Pos(CpoPdr(Ax), "[", 2)
                        PosFim = MOcor_Pos(CpoPdr(Ax), "]", 2)
                        SelMasc = Replace((Mid(CpoPdr(Ax), PosIni, PosFim - PosIni + 1)), " ", "")
                        If SelMasc = "[D##/##/##]" Or SelMasc = "[D##/##/####]" Then DataOk = True: Exit For
                    End If
                Next Ax
                If DataOk = False Then
                    SQL = SQL + AspTip + Trim(MNull(TblTotal(SelGri))) + AspTip
                Else
                    SQL = SQL + AspTip + CStr(Format(Trim(TblTotal(SelGri)), "YYYY/MM/DD")) + AspTip
                End If
                SQL = SQL + ","
            Next A
            For A = GrupoOk + 1 To 10
                SQL = SQL + AspTip + "" + AspTip
                SQL = SQL + ","
            Next A
            Qtd = 0
            For A = 0 To ListaCamposTotais.ListCount - 1
                If ListaCamposTotais.Selected(A) = True Then
                    SelGri = Trim(Mid(ListaCamposTotais.List(A), 196, 25))
                    If Not (IsNull(TblTotal(SelGri))) Then
                        MascTip = "9999999999#.##": MascCpo = TblTotal(SelGri): Mascara
                    Else
                        MascTip = "9999999999#.##": MascCpo = "0": Mascara
                    End If
                    SQL = SQL + MSqlStr(MascRet)
                    If A <> 10 Then SQL = SQL + ","
                    Qtd = Qtd + 1
                End If
            Next A
            For A = Qtd + 1 To 10
                SQL = SQL + MSqlStr("0")
                If A <> 10 Then SQL = SQL + ","
            Next A
            SQL = SQL + ")"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '********************************************************************************************************************
            '********************************************************************************************************************
            TblTotal.MoveNext
        Wend
    End If
    Set TblTotal = Nothing
    '****************************************************************************************************************************
    '  SQL = "ALTER TABLE " + UsuarioOracle + ".BIRel MODIFY ( "
    '  For A = 1 To 10
    '      SQL = SQL + "GRUPO" + Right("00" + CStr(A), 2) + " VARCHAR2(80)"
    '      If A <> 10 Then SQL = SQL + "," + Chr(13)
    '  Next A
    '  SQL = SQL + ")"
    '  AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio do BI ..."
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "BI" + Right("00" + CStr(GrupoOk), 2) + Right("00" + CStr(Qtd), 2) + ".RPT"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = Me.Caption
    Imprimir.Action = 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
Private Sub CmdTotaisDesc_Click()
    ListaTotalDesc.Visible = True
    TxtFraTotalDisp = ""
    ListaTotalDesc.Clear
End Sub
Private Sub ListaTotal_DblClick()
    ListaTotal.Visible = False
    ListaTotalDesc.Visible = True
    ListaTotalDesc.SetFocus
End Sub
Private Sub ListaTotalDesc_DblClick()
    Dim Lista(9999)
    Cpo = ListaTotalDesc
    AA = 0
    For A = 1 To ListaTotalDesc.ListCount
        If ListaTotalDesc.List(A - 1) <> Cpo Then
            AA = AA + 1
            If AA = 1 Then
                CpoLis = Mid(ListaTotalDesc.List(A - 1), 3)
                Lista(AA) = "  " + CpoLis
            Else
                Lista(AA) = ListaTotalDesc.List(A - 1)
            End If
        End If
    Next A
    ListaTotalDesc.Clear
    For A = 1 To AA
        ListaTotalDesc.AddItem Lista(A)
    Next A
    If ListaTotalDesc.ListCount = 0 Then
        ChkListaTotalDesc.Value = 0
    End If
End Sub
Private Sub ChkListaTotalDesc_Click()
    If ListaTotalDesc.ListCount = 0 Then
        ChkListaTotalDesc.Value = 0
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    FavoritoOk = False
    If FocoPoint = False Then Exit Sub
    FocoPoint = False
    Foco = Transfer
    Foco.SetFocus
End Sub

