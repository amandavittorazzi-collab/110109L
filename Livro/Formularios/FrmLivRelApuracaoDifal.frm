VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivRelApuracaoDifal 
   Caption         =   "Livros de Apuração de Icms-Difal"
   ClientHeight    =   6435
   ClientLeft      =   60
   ClientTop       =   390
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
   Icon            =   "FrmLivRelApuracaoDifal.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6495
      Left            =   30
      TabIndex        =   0
      Top             =   -60
      Width           =   11475
      Begin VB.TextBox TxtUf 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         Locked          =   -1  'True
         MaxLength       =   16
         TabIndex        =   2
         Top             =   150
         Width           =   420
      End
      Begin VB.TextBox TxtTotCreditosFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   34
         Top             =   4410
         Width           =   2000
      End
      Begin VB.TextBox TxtOutDebFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   32
         Top             =   4140
         Width           =   2000
      End
      Begin VB.TextBox TxtOutCredFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         TabIndex        =   36
         Top             =   4710
         Width           =   2000
      End
      Begin VB.TextBox TxtSldDevAntFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         TabIndex        =   38
         Top             =   4995
         Width           =   2000
      End
      Begin VB.TextBox TxtDeducoesFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         TabIndex        =   40
         Top             =   5280
         Width           =   2000
      End
      Begin VB.TextBox TxtRecolFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         Locked          =   -1  'True
         TabIndex        =   42
         Top             =   5565
         Width           =   2000
      End
      Begin VB.TextBox TxtSldCredTransportarFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         Locked          =   -1  'True
         TabIndex        =   44
         Top             =   5850
         Width           =   2000
      End
      Begin VB.TextBox TxtDebEspFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         TabIndex        =   46
         Top             =   6135
         Width           =   2000
      End
      Begin VB.TextBox TxtSldCredAntDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   6
         Top             =   720
         Width           =   2000
      End
      Begin VB.TextBox TxtTotDebitosDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   8
         Top             =   1005
         Width           =   2000
      End
      Begin VB.TextBox TxtOutDebDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   10
         Top             =   1290
         Width           =   2000
      End
      Begin VB.TextBox TxtTotCreditosDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   12
         Top             =   1575
         Width           =   2000
      End
      Begin VB.TextBox TxtOutCredDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   14
         Top             =   1860
         Width           =   2000
      End
      Begin VB.TextBox TxtSldDevAntDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   16
         Top             =   2145
         Width           =   2000
      End
      Begin VB.TextBox TxtDeducoesDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   18
         Top             =   2430
         Width           =   2000
      End
      Begin VB.TextBox TxtRecolDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   2715
         Width           =   2000
      End
      Begin VB.TextBox TxtSldCredTransportarDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   3000
         Width           =   2000
      End
      Begin VB.TextBox TxtDebEspDifal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         TabIndex        =   24
         Top             =   3285
         Width           =   2000
      End
      Begin VB.TextBox TxtSldCredAntFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         TabIndex        =   28
         Top             =   3570
         Width           =   2000
      End
      Begin VB.TextBox TxtTotDebitosFecp 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800080&
         Height          =   285
         Left            =   2850
         TabIndex        =   30
         Top             =   3855
         Width           =   2000
      End
      Begin VB.TextBox TxtCodigoReceita 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2850
         MaxLength       =   16
         TabIndex        =   4
         Top             =   435
         Width           =   1140
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   795
         Left            =   9330
         TabIndex        =   52
         ToolTipText     =   "Sair"
         Top             =   5460
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal.frx":030A
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   795
         Left            =   7320
         TabIndex        =   51
         ToolTipText     =   "Gerar Relatório"
         Top             =   5460
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal.frx":0624
      End
      Begin Threed.SSCommand CmdGravarOk 
         Height          =   795
         Left            =   9330
         TabIndex        =   50
         ToolTipText     =   "Gravar Valores"
         Top             =   4680
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal.frx":093E
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   795
         Left            =   7320
         TabIndex        =   49
         ToolTipText     =   "Filtrar Dados - Buscando Valores e Calcular"
         Top             =   4680
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivRelApuracaoDifal.frx":1218
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   -90
         Top             =   6150
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Label LblSldDevTransportarFecpTit 
         AutoSize        =   -1  'True
         Caption         =   "(=) Sld.Dev.Fecp :"
         Height          =   210
         Left            =   5220
         TabIndex        =   47
         Top             =   5880
         Width           =   1305
      End
      Begin VB.Label LblSldDevTransportarDifalTit 
         AutoSize        =   -1  'True
         Caption         =   "(=) Sld.Dev.Difal :"
         Height          =   210
         Left            =   5160
         TabIndex        =   25
         Top             =   3060
         Width           =   1260
      End
      Begin VB.Label LblSldDevTransportarFecp 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   4860
         TabIndex        =   48
         Top             =   6135
         Width           =   1995
      End
      Begin VB.Label LblSldDevTransportarDifal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   4860
         TabIndex        =   26
         Top             =   3285
         Width           =   1995
      End
      Begin VB.Label LblTotCreditosFecp 
         AutoSize        =   -1  'True
         Caption         =   "16-&Total de Créditos Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   33
         Top             =   4425
         Width           =   1950
      End
      Begin VB.Label LblOutCredFecp 
         AutoSize        =   -1  'True
         Caption         =   "17-&Outros Créditos Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   35
         Top             =   4710
         Width           =   1875
      End
      Begin VB.Label LblSldDevAntFecp 
         AutoSize        =   -1  'True
         Caption         =   "18-&Saldo Devedor Anterior Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   37
         Top             =   4995
         Width           =   2430
      End
      Begin VB.Label LblDeducoesFecp 
         AutoSize        =   -1  'True
         Caption         =   "19-&Deduções Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   39
         Top             =   5280
         Width           =   1470
      End
      Begin VB.Label LblRecolFecp 
         AutoSize        =   -1  'True
         Caption         =   "20-&Recolhimento Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   41
         Top             =   5565
         Width           =   1695
      End
      Begin VB.Label LblSldCredTransportarFecp 
         AutoSize        =   -1  'True
         Caption         =   "21-&Saldo Credor Transp Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   43
         Top             =   5850
         Width           =   2235
      End
      Begin VB.Label LblDebEspFecp 
         AutoSize        =   -1  'True
         Caption         =   "22-&Débito Especial Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   45
         Top             =   6135
         Width           =   1830
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "01-&UF :"
         Height          =   210
         Left            =   450
         TabIndex        =   1
         Top             =   150
         Width           =   525
      End
      Begin VB.Label LblSldCredAntDifal 
         AutoSize        =   -1  'True
         Caption         =   "03-&Saldo Credor Anterior Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   5
         Top             =   720
         Width           =   2265
      End
      Begin VB.Label LblTotDebitosDifal 
         AutoSize        =   -1  'True
         Caption         =   "04-&Total de Débitos Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   7
         Top             =   1005
         Width           =   1845
      End
      Begin VB.Label LblOutDebDifal 
         AutoSize        =   -1  'True
         Caption         =   "05-&Outros Débitos Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   9
         Top             =   1290
         Width           =   1770
      End
      Begin VB.Label LblTotCreditosDifal 
         AutoSize        =   -1  'True
         Caption         =   "06-&Total de Créditos Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   11
         Top             =   1575
         Width           =   1905
      End
      Begin VB.Label LblOutCredDifal 
         AutoSize        =   -1  'True
         Caption         =   "07-&Outros Créditos Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   13
         Top             =   1860
         Width           =   1830
      End
      Begin VB.Label LblSldDevAntDifal 
         AutoSize        =   -1  'True
         Caption         =   "08-&Saldo Devedor Anterior Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   15
         Top             =   2145
         Width           =   2385
      End
      Begin VB.Label LblDeducoesDifal 
         AutoSize        =   -1  'True
         Caption         =   "09-&Deduções Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   17
         Top             =   2430
         Width           =   1425
      End
      Begin VB.Label LblRecolDifal 
         AutoSize        =   -1  'True
         Caption         =   "10-&Recolhimento Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   19
         Top             =   2715
         Width           =   1650
      End
      Begin VB.Label LblSldCredTransportarDifal 
         AutoSize        =   -1  'True
         Caption         =   "11-&Saldo Credor Transp Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   21
         Top             =   3000
         Width           =   2190
      End
      Begin VB.Label LblDebEspDifal 
         AutoSize        =   -1  'True
         Caption         =   "12-&Débito Especial Difal :"
         Height          =   210
         Left            =   450
         TabIndex        =   23
         Top             =   3285
         Width           =   1785
      End
      Begin VB.Label LblSldCredAntFecp 
         AutoSize        =   -1  'True
         Caption         =   "13-&Saldo Credor Anterior Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   27
         Top             =   3570
         Width           =   2310
      End
      Begin VB.Label LblTotDebitosFecp 
         AutoSize        =   -1  'True
         Caption         =   "14-&Total de Débitos Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   29
         Top             =   3855
         Width           =   1890
      End
      Begin VB.Label LblOutDebFecp 
         AutoSize        =   -1  'True
         Caption         =   "15-&Outros Débitos Fecp :"
         ForeColor       =   &H00800080&
         Height          =   210
         Left            =   450
         TabIndex        =   31
         Top             =   4140
         Width           =   1815
      End
      Begin VB.Label LblReceita 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "02-&Cod. Receita :"
         Height          =   210
         Left            =   450
         TabIndex        =   3
         Top             =   435
         Width           =   1260
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A partir de 2017"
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
         Left            =   8205
         TabIndex        =   54
         Top             =   3600
         Width           =   2205
      End
      Begin VB.Label LblMesAno 
         Alignment       =   2  'Center
         BackColor       =   &H00D6C6B5&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MÊS : 01/00"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   7000
         TabIndex        =   53
         Top             =   840
         Width           =   4300
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2835
         Left            =   7000
         Picture         =   "FrmLivRelApuracaoDifal.frx":1AF2
         Stretch         =   -1  'True
         Top             =   1230
         Width           =   4300
      End
   End
End
Attribute VB_Name = "FrmLivRelApuracaoDifal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TabelaDestinatario As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    LblMesAno = "Mês/Ano : " + Format(TblWorkEmp("Data"), "MM/YYYY")
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        TabelaDestinatario = "CadCliente"
    Else
        TabelaDestinatario = "CadDestinatario"
    End If
    '****************************************************************************************************************************
    LimpaCampos
    '****************************************************************************************************************************
    TxtUf = EmpresaUF
    '****************************************************************************************************************************
    TxtUf.SetFocus
    '****************************************************************************************************************************
End Sub
Private Sub CmdFiltrar_Click()
    Me.Hide
    Msg = MsgBox("Deseja Importar Movimentos de Débito e Crédito ???", vbQuestion + vbYesNo, "Atenção !!!")
    Me.Show: DoEvents
    If Msg = vbNo Then Exit Sub
    '*****************************************************************************************************************************
    CmdFiltrar.Enabled = False
    CmdGravarOk.Enabled = False
    CmdImpOk.Enabled = False
    CmdImpCancel.Enabled = False
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If (CaminhoSistemaTerceiros = "RAFAS" And Desenvolvimento = True) Or EmpresaUF = "RS" Then
        '*************************************************************************************************************************
        '***************************************** CREDITOS **********************************************************************
        '*************************************************************************************************************************
        SQL = " SELECT C.UF," + Chr(13)
        SQL = SQL + " DECODE (TO_CHAR (G.Data,'MM/RRRR') ,TO_CHAR (G.DocumentoData,'MM/RRRR') ,'RS99993006','RS99993005') AS Codigo," + Chr(13)
        SQL = SQL + " SUM(I.IcmsDest) AS VrCredito,SUM(I.ValorIcmsDifal) AS ValorIcmsDifal,SUM(I.Fecp) AS VrFecp" + Chr(13)
        SQL = SQL + " FROM EstGems G,EstGemsItem I,CadFornecedor F,Cep C" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
        SQL = SQL + " AND   C.UF <> " + MSqlStr(EmpresaUF) + Chr(13)
        SQL = SQL + " AND   (SUBSTR(G.cfop ,2) IN ('551','556')" + Chr(13)
        SQL = SQL + "        OR F.Simples = 'S'" + Chr(13)
        SQL = SQL + "       )" + Chr(13)
        SQL = SQL + " GROUP BY C.Uf,DECODE (TO_CHAR (G.Data,'MM/RRRR') ,TO_CHAR (G.DocumentoData,'MM/RRRR') ,'RS99993006','RS99993005')" + Chr(13)
        SQL = SQL + " ORDER BY C.Uf,DECODE (TO_CHAR (G.Data,'MM/RRRR') ,TO_CHAR (G.DocumentoData,'MM/RRRR') ,'RS99993006','RS99993005')"
        Set TblConsCredito = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCredito.EOF) Then
            TblConsCredito.MoveFirst
            While Not (TblConsCredito.EOF)
                '*****************************************************************************************************************
                TxtUf = TblConsCredito("Uf")
                '*****************************************************************************************************************
                TxtCodigoReceita = TblConsCredito("Codigp")
                '*****************************************************************************************************************
                TxtTotDebitosDifal = PFormat(TblConsCredito("ValorIcmsDifal"), "999999999999#,##")
                TxtTotDebitosFecp = PFormat(TblConsCredito("VrFecp"), "999999999999#,##")
                '*****************************************************************************************************************
                Calcular
                '*****************************************************************************************************************
                SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   UF      = " + MSqlStr(TblConsCredito("Uf"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
                    SQL = SQL + " CodigoReceita = " + MSqlStr(CodigoReceita) + "," + Chr(13)
                    SQL = SQL + " TotDebitosDifal = " + MSqlNum(TblCons("ValorIcmsDifal")) + "," + Chr(13)
                    SQL = SQL + " TotDebitosFecp = " + MSqlNum(TblCons("VrFecp")) + "," + Chr(13)
                    SQL = SQL + " SldCredTransportarDifal = " + MSqlNum(TxtSldCredTransportarDifal) + "," + Chr(13)
                    SQL = SQL + " SldCredTransportarFecp = " + MSqlNum(TxtSldCredTransportarFecp) + "," + Chr(13)
                    SQL = SQL + " SldDevTransportarDifal = " + MSqlNum(LblSldDevTransportarDifal) + "," + Chr(13)
                    SQL = SQL + " SldDevTransportarFecp = " + MSqlNum(LblSldDevTransportarFecp) + " " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                    SQL = SQL + " AND   UF      = " + MSqlStr(TblCons("Uf"))
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO  LivSaldoApuDifal        (" + Chr(13)
                    SQL = SQL + " Empresa," + Chr(13)
                    SQL = SQL + " MesAno," + Chr(13)
                    SQL = SQL + " Uf," + Chr(13)
                    SQL = SQL + " CodigoReceita," + Chr(13)
                    SQL = SQL + " SldCredAntDifal," + Chr(13)
                    SQL = SQL + " TotDebitosDifal," + Chr(13)
                    SQL = SQL + " OutDebDifal," + Chr(13)
                    SQL = SQL + " TotCreditosDifal," + Chr(13)
                    SQL = SQL + " OutCredDifal," + Chr(13)
                    SQL = SQL + " SldDevAntDifal," + Chr(13)
                    SQL = SQL + " DeducoesDifal," + Chr(13)
                    SQL = SQL + " RecolDifal," + Chr(13)
                    SQL = SQL + " SldCredTransportarDifal," + Chr(13)
                    SQL = SQL + " DebEspDifal," + Chr(13)
                    SQL = SQL + " SldCredAntFecp," + Chr(13)
                    SQL = SQL + " TotDebFecp," + Chr(13)
                    SQL = SQL + " OutDebFecp," + Chr(13)
                    SQL = SQL + " TotCreditosFecp," + Chr(13)
                    SQL = SQL + " OutCredFecp," + Chr(13)
                    SQL = SQL + " SLDDEVANTFECP," + Chr(13)
                    SQL = SQL + " DeducoesFecp," + Chr(13)
                    SQL = SQL + " RecolFecp," + Chr(13)
                    SQL = SQL + " SldCredTransportarFecp," + Chr(13)
                    SQL = SQL + " DebEspFecp," + Chr(13)
                    SQL = SQL + " SldDevTransportarDifal," + Chr(13)
                    SQL = SQL + " SldDevTransportarFecp)" + Chr(13)
                    SQL = SQL + " VALUES             (" + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "              ," + Chr(13)                                                          'Empresa
                    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " ," + Chr(13)                                                          'MesAno
                    SQL = SQL + MSqlStr(TblConsCredito("Uf")) + "               ," + Chr(13)                                                          'Uf
                    SQL = SQL + MSqlStr(TxtCodigoReceita) + "                   ," + Chr(13)                                                          'CodigoReceita
                    SQL = SQL + MSqlNum(TxtSldCredAntDifal) + "                 ," + Chr(13)                                                          'SldCredAntDifal
                    SQL = SQL + MSqlNum(TxtTotDebitosDifal) + "                 ," + Chr(13)                                                          'TotDebitosDifal
                    SQL = SQL + MSqlNum(TxtOutDebDifal) + "                     ," + Chr(13)                                                          'OutDebDifal
                    SQL = SQL + MSqlNum(TxtTotCreditosDifal) + "                ," + Chr(13)                                                          'TotCreditosDifal
                    SQL = SQL + MSqlNum(TxtOutCredDifal) + "                    ," + Chr(13)                                                          'OutCredDifal
                    SQL = SQL + MSqlNum(TxtSldDevAntDifal) + "                  ," + Chr(13)                                                          'SldDevAntDifal
                    SQL = SQL + MSqlNum(TxtDeducoesDifal) + "                   ," + Chr(13)                                                          'DeducoesDifal
                    SQL = SQL + MSqlNum(TxtRecolDifal) + "                      ," + Chr(13)                                                          'RecolDifal
                    SQL = SQL + MSqlNum(TxtSldCredTransportarDifal) + "         ," + Chr(13)                                                          'SldCredTransportarDifal
                    SQL = SQL + MSqlNum(TxtDebEspDifal) + "                     ," + Chr(13)                                                          'DebEspDifal
                    SQL = SQL + MSqlNum(TxtSldCredAntFecp) + "                  ," + Chr(13)                                                          'SldCredAntFecp
                    SQL = SQL + MSqlNum(TxtTotDebFecp) + "                      ," + Chr(13)                                                          'TotDebFecp
                    SQL = SQL + MSqlNum(TxtOutDebFecp) + "                      ," + Chr(13)                                                          'OutDebFecp
                    SQL = SQL + MSqlNum(TxtTotCreditosFecp) + "                 ," + Chr(13)                                                          'TotCreditosFecp
                    SQL = SQL + MSqlNum(TxtOutCredFecp) + "                     ," + Chr(13)                                                          'OutCredFecp
                    SQL = SQL + MSqlNum(TxtSldDevAntFecp) + "                   ," + Chr(13)                                                          'SldDevAntFecp
                    SQL = SQL + MSqlNum(TxtDeducoesFecp) + "                    ," + Chr(13)                                                          'DeducoesFecp
                    SQL = SQL + MSqlNum(TxtRecolFecp) + "                       ," + Chr(13)                                                          'RecolFecp
                    SQL = SQL + MSqlNum(TxtSldCredTransportarFecp) + "          ," + Chr(13)                                                          'SldCredTransportarFecp
                    SQL = SQL + MSqlNum(TxtDebEspFecp) + "                      ," + Chr(13)                                                          'DebEspFecp
                    SQL = SQL + MSqlNum(LblSldDevTransportarDifal) + "          ," + Chr(13)                                                          'SldDevTransportarDifal
                    SQL = SQL + MSqlNum(LblSldDevTransportarFecp) + "           )" + Chr(13)                                                          'SldDevTransportarFecp
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblCons = Nothing
                TblConsDebito.MoveNext
            Wend
        End If
        Set TblConsDebito = Nothing
        '*************************************************************************************************************************
    End If
    
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
    If AA = AA Then
        
        
        AA = AA
    Else
        '*************************************************************************************************************************
        '***************************************** CREDITOS **********************************************************************
        '*************************************************************************************************************************
        SQL = " SELECT C.UF," + Chr(13)
        SQL = SQL + " SUM(I.IcmsDest) AS VrCredito,SUM(I.ValorIcmsDifal) AS ValorIcmsDifal,SUM(I.Fecp) AS VrFecp" + Chr(13)
        SQL = SQL + " FROM EstGems G,EstGemsItem I,CadFornecedor F,Cep C" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   G.DocumentoEmitente = F.Codigo" + Chr(13)
        SQL = SQL + " AND   F.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   G.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   G.TipoGems = " + MSqlStr("1") + Chr(13)
        SQL = SQL + " AND   G.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
        SQL = SQL + " AND   C.UF = " + MSqlStr(EmpresaUF) + Chr(13)
        SQL = SQL + " GROUP BY C.UF" + Chr(13)
        SQL = SQL + " ORDER BY C.UF"
        Set TblConsCredito = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCredito.EOF) Then
            TblConsCredito.MoveFirst
            While Not (TblConsCredito.EOF)
                TxtUf = TblConsCredito("Uf")
                '*****************************************************************************************************************
                SQL = " SELECT CodigoReceita" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT CodigoReceita FROM LivSaldoApuDifal" + Chr(13)
                SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "       AND   UF      = " + MSqlStr(TblConsCredito("Uf")) + Chr(13)
                SQL = SQL + "       ORDER BY SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) DESC" + Chr(13)
                SQL = SQL + "      ) A" + Chr(13)
                SQL = SQL + " WHERE ROWNUM = 1"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                CodigoReceita = MNull(TblCons("CodigoReceita"))
                If CodigoReceita <> "" Then
                    TxtCodigoReceita = CodigoReceita
                End If
                Set TblCons = Nothing
                '*****************************************************************************************************************
                TxtTotCreditosDifal = PFormat(TblConsCredito("ValorIcmsDifal"), "999999999999#,##")
                TxtTotCreditosFecp = PFormat(TblConsCredito("VrFecp"), "999999999999#,##")
                '*****************************************************************************************************************
                Calcular
                '*****************************************************************************************************************
                SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   UF      = " + MSqlStr(TblConsCredito("Uf"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
                    SQL = SQL + " CodigoReceita = " + MSqlStr(TxtCodigoReceita) + "," + Chr(13)
                    SQL = SQL + " TotCreditosDifal = " + MSqlNum(TblConsCredito("ValorIcmsDifal")) + "," + Chr(13)
                    SQL = SQL + " TotCreditosFecp = " + MSqlNum(TblConsCredito("VrFecp")) + "," + Chr(13)
                    SQL = SQL + " SldCredTransportarDifal = " + MSqlNum(TxtSldCredTransportarDifal) + "," + Chr(13)
                    SQL = SQL + " SldCredTransportarFecp = " + MSqlNum(TxtSldCredTransportarFecp) + "," + Chr(13)
                    SQL = SQL + " SldDevTransportarDifal = " + MSqlNum(LblSldDevTransportarDifal) + "," + Chr(13)
                    SQL = SQL + " SldDevTransportarFecp = " + MSqlNum(LblSldDevTransportarFecp) + " " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                    SQL = SQL + " AND   UF      = " + MSqlStr(TblConsCredito("Uf"))
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO  LivSaldoApuDifal        (" + Chr(13)
                    SQL = SQL + " Empresa," + Chr(13)
                    SQL = SQL + " MesAno," + Chr(13)
                    SQL = SQL + " Uf," + Chr(13)
                    SQL = SQL + " CodigoReceita," + Chr(13)
                    SQL = SQL + " SldCredAntDifal," + Chr(13)
                    SQL = SQL + " TotDebitosDifal," + Chr(13)
                    SQL = SQL + " OutDebDifal," + Chr(13)
                    SQL = SQL + " TotCreditosDifal," + Chr(13)
                    SQL = SQL + " OutCredDifal," + Chr(13)
                    SQL = SQL + " SldDevAntDifal," + Chr(13)
                    SQL = SQL + " DeducoesDifal," + Chr(13)
                    SQL = SQL + " RecolDifal," + Chr(13)
                    SQL = SQL + " SldCredTransportarDifal," + Chr(13)
                    SQL = SQL + " DebEspDifal," + Chr(13)
                    SQL = SQL + " SldCredAntFecp," + Chr(13)
                    SQL = SQL + " TotDebFecp," + Chr(13)
                    SQL = SQL + " OutDebFecp," + Chr(13)
                    SQL = SQL + " TotCreditosFecp," + Chr(13)
                    SQL = SQL + " OutCredFecp," + Chr(13)
                    SQL = SQL + " SLDDEVANTFECP," + Chr(13)
                    SQL = SQL + " DeducoesFecp," + Chr(13)
                    SQL = SQL + " RecolFecp," + Chr(13)
                    SQL = SQL + " SldCredTransportarFecp," + Chr(13)
                    SQL = SQL + " DebEspFecp," + Chr(13)
                    SQL = SQL + " SldDevTransportarDifal," + Chr(13)
                    SQL = SQL + " SldDevTransportarFecp)" + Chr(13)
                    SQL = SQL + " VALUES             (" + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "              ," + Chr(13)                                                          'Empresa
                    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " ," + Chr(13)                                                          'MesAno
                    SQL = SQL + MSqlStr(TblConsCredito("Uf")) + "               ," + Chr(13)                                                          'Uf
                    SQL = SQL + MSqlStr(TxtCodigoReceita) + "                      ," + Chr(13)                                                       'CodigoReceita
                    SQL = SQL + MSqlNum(TxtSldCredAntDifal) + "                 ," + Chr(13)                                                          'SldCredAntDifal
                    SQL = SQL + MSqlNum(TxtTotDebitosDifal) + "                 ," + Chr(13)                                                          'TotDebitosDifal
                    SQL = SQL + MSqlNum(TxtOutDebDifal) + "                     ," + Chr(13)                                                          'OutDebDifal
                    SQL = SQL + MSqlNum(TxtTotCreditosDifal) + "                ," + Chr(13)                                                          'TotCreditosDifal
                    SQL = SQL + MSqlNum(TxtOutCredDifal) + "                    ," + Chr(13)                                                          'OutCredDifal
                    SQL = SQL + MSqlNum(TxtSldDevAntDifal) + "                  ," + Chr(13)                                                          'SldDevAntDifal
                    SQL = SQL + MSqlNum(TxtDeducoesDifal) + "                   ," + Chr(13)                                                          'DeducoesDifal
                    SQL = SQL + MSqlNum(TxtRecolDifal) + "                      ," + Chr(13)                                                          'RecolDifal
                    SQL = SQL + MSqlNum(TxtSldCredTransportarDifal) + "         ," + Chr(13)                                                          'SldCredTransportarDifal
                    SQL = SQL + MSqlNum(TxtDebEspDifal) + "                     ," + Chr(13)                                                          'DebEspDifal
                    SQL = SQL + MSqlNum(TxtSldCredAntFecp) + "                  ," + Chr(13)                                                          'SldCredAntFecp
                    SQL = SQL + MSqlNum(TxtTotDebFecp) + "                      ," + Chr(13)                                                          'TotDebFecp
                    SQL = SQL + MSqlNum(TxtOutDebFecp) + "                      ," + Chr(13)                                                          'OutDebFecp
                    SQL = SQL + MSqlNum(TxtTotCreditosFecp) + "                 ," + Chr(13)                                                          'TotCreditosFecp
                    SQL = SQL + MSqlNum(TxtOutCredFecp) + "                     ," + Chr(13)                                                          'OutCredFecp
                    SQL = SQL + MSqlNum(TxtSldDevAntFecp) + "                   ," + Chr(13)                                                          'SldDevAntFecp
                    SQL = SQL + MSqlNum(TxtDeducoesFecp) + "                    ," + Chr(13)                                                          'DeducoesFecp
                    SQL = SQL + MSqlNum(TxtRecolFecp) + "                       ," + Chr(13)                                                          'RecolFecp
                    SQL = SQL + MSqlNum(TxtSldCredTransportarFecp) + "          ," + Chr(13)                                                          'SldCredTransportarFecp
                    SQL = SQL + MSqlNum(TxtDebEspFecp) + "                      ," + Chr(13)                                                          'DebEspFecp
                    SQL = SQL + MSqlNum(LblSldDevTransportarDifal) + "          ," + Chr(13)                                                          'SldDevTransportarDifal
                    SQL = SQL + MSqlNum(LblSldDevTransportarFecp) + "           )" + Chr(13)                                                          'SldDevTransportarFecp
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblCons = Nothing
                TblConsCredito.MoveNext
            Wend
        End If
        Set TblConsCredito = Nothing
        '*************************************************************************************************************************
        '***************************************** DEBITOS ***********************************************************************
        '*************************************************************************************************************************
        SQL = " SELECT C.UF," + Chr(13)
        SQL = SQL + " SUM(I.IcmsDest) AS VrDebito,SUM(I.IcmsRemet) AS ValorIcmsDifal,SUM(I.Fecp) AS VrFecp" + Chr(13)
        SQL = SQL + " FROM VendaPedido V,VendaPedidoItem I,CadDestinatario D,Cep C" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + " AND   V.Destinatario = D.Codigo" + Chr(13)
        SQL = SQL + " AND   D.Cep = C.Codigo" + Chr(13)
        SQL = SQL + " AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   V.DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   V.EntSai= 'S'" + Chr(13)
        SQL = SQL + " AND   V.TipoMovimento IN (SELECT Codigo FROM   CadTipoMovimento WHERE  LivrosIcms='X')" + Chr(13)
        SQL = SQL + " AND   C.UF = " + MSqlStr(EmpresaUF) + Chr(13)
        SQL = SQL + " GROUP BY C.UF" + Chr(13)
        SQL = SQL + " ORDER BY C.UF"
        Set TblConsDebito = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsDebito.EOF) Then
            TblConsDebito.MoveFirst
            While Not (TblConsDebito.EOF)
                TxtUf = TblConsDebito("Uf")
                '*****************************************************************************************************************
                SQL = " SELECT CodigoReceita" + Chr(13)
                SQL = SQL + " FROM (" + Chr(13)
                SQL = SQL + "       SELECT CodigoReceita FROM LivSaldoApuDifal" + Chr(13)
                SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + "       AND   UF      = " + MSqlStr(TblConsDebito("Uf")) + Chr(13)
                SQL = SQL + "       ORDER BY SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) DESC" + Chr(13)
                SQL = SQL + "      ) A" + Chr(13)
                SQL = SQL + " WHERE ROWNUM = 1"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                CodigoReceita = MNull(TblCons("CodigoReceita"))
                If CodigoReceita <> "" Then
                    TxtCodigoReceita = CodigoReceita
                End If
                Set TblCons = Nothing
                '*****************************************************************************************************************
                TxtTotDebitosDifal = PFormat(TblConsDebito("ValorIcmsDifal"), "999999999999#,##")
                TxtTotDebitosFecp = PFormat(TblConsDebito("VrFecp"), "999999999999#,##")
                '*****************************************************************************************************************
                Calcular
                '*****************************************************************************************************************
                SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   UF      = " + MSqlStr(TblConsDebito("Uf"))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
                    SQL = SQL + " CodigoReceita = " + MSqlStr(CodigoReceita) + "," + Chr(13)
                    SQL = SQL + " TotDebitosDifal = " + MSqlNum(TblConsDebito("ValorIcmsDifal")) + "," + Chr(13)
                    SQL = SQL + " TotDebitosFecp = " + MSqlNum(TblConsDebito("VrFecp")) + "," + Chr(13)
                    SQL = SQL + " SldCredTransportarDifal = " + MSqlNum(TxtSldCredTransportarDifal) + "," + Chr(13)
                    SQL = SQL + " SldCredTransportarFecp = " + MSqlNum(TxtSldCredTransportarFecp) + "," + Chr(13)
                    SQL = SQL + " SldDevTransportarDifal = " + MSqlNum(LblSldDevTransportarDifal) + "," + Chr(13)
                    SQL = SQL + " SldDevTransportarFecp = " + MSqlNum(LblSldDevTransportarFecp) + " " + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                    SQL = SQL + " AND   UF      = " + MSqlStr(TblConsDebito("Uf"))
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO  LivSaldoApuDifal        (" + Chr(13)
                    SQL = SQL + " Empresa," + Chr(13)
                    SQL = SQL + " MesAno," + Chr(13)
                    SQL = SQL + " Uf," + Chr(13)
                    SQL = SQL + " CodigoReceita," + Chr(13)
                    SQL = SQL + " SldCredAntDifal," + Chr(13)
                    SQL = SQL + " TotDebitosDifal," + Chr(13)
                    SQL = SQL + " OutDebDifal," + Chr(13)
                    SQL = SQL + " TotCreditosDifal," + Chr(13)
                    SQL = SQL + " OutCredDifal," + Chr(13)
                    SQL = SQL + " SldDevAntDifal," + Chr(13)
                    SQL = SQL + " DeducoesDifal," + Chr(13)
                    SQL = SQL + " RecolDifal," + Chr(13)
                    SQL = SQL + " SldCredTransportarDifal," + Chr(13)
                    SQL = SQL + " DebEspDifal," + Chr(13)
                    SQL = SQL + " SldCredAntFecp," + Chr(13)
                    SQL = SQL + " TotDebFecp," + Chr(13)
                    SQL = SQL + " OutDebFecp," + Chr(13)
                    SQL = SQL + " TotCreditosFecp," + Chr(13)
                    SQL = SQL + " OutCredFecp," + Chr(13)
                    SQL = SQL + " SLDDEVANTFECP," + Chr(13)
                    SQL = SQL + " DeducoesFecp," + Chr(13)
                    SQL = SQL + " RecolFecp," + Chr(13)
                    SQL = SQL + " SldCredTransportarFecp," + Chr(13)
                    SQL = SQL + " DebEspFecp," + Chr(13)
                    SQL = SQL + " SldDevTransportarDifal," + Chr(13)
                    SQL = SQL + " SldDevTransportarFecp)" + Chr(13)
                    SQL = SQL + " VALUES             (" + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "              ," + Chr(13)                                                          'Empresa
                    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " ," + Chr(13)                                                          'MesAno
                    SQL = SQL + MSqlStr(TblConsCredito("Uf")) + "               ," + Chr(13)                                                          'Uf
                    SQL = SQL + MSqlStr(TxtCodigoReceita) + "                   ," + Chr(13)                                                          'CodigoReceita
                    SQL = SQL + MSqlNum(TxtSldCredAntDifal) + "                 ," + Chr(13)                                                          'SldCredAntDifal
                    SQL = SQL + MSqlNum(TxtTotDebitosDifal) + "                 ," + Chr(13)                                                          'TotDebitosDifal
                    SQL = SQL + MSqlNum(TxtOutDebDifal) + "                     ," + Chr(13)                                                          'OutDebDifal
                    SQL = SQL + MSqlNum(TxtTotCreditosDifal) + "                ," + Chr(13)                                                          'TotCreditosDifal
                    SQL = SQL + MSqlNum(TxtOutCredDifal) + "                    ," + Chr(13)                                                          'OutCredDifal
                    SQL = SQL + MSqlNum(TxtSldDevAntDifal) + "                  ," + Chr(13)                                                          'SldDevAntDifal
                    SQL = SQL + MSqlNum(TxtDeducoesDifal) + "                   ," + Chr(13)                                                          'DeducoesDifal
                    SQL = SQL + MSqlNum(TxtRecolDifal) + "                      ," + Chr(13)                                                          'RecolDifal
                    SQL = SQL + MSqlNum(TxtSldCredTransportarDifal) + "         ," + Chr(13)                                                          'SldCredTransportarDifal
                    SQL = SQL + MSqlNum(TxtDebEspDifal) + "                     ," + Chr(13)                                                          'DebEspDifal
                    SQL = SQL + MSqlNum(TxtSldCredAntFecp) + "                  ," + Chr(13)                                                          'SldCredAntFecp
                    SQL = SQL + MSqlNum(TxtTotDebFecp) + "                      ," + Chr(13)                                                          'TotDebFecp
                    SQL = SQL + MSqlNum(TxtOutDebFecp) + "                      ," + Chr(13)                                                          'OutDebFecp
                    SQL = SQL + MSqlNum(TxtTotCreditosFecp) + "                 ," + Chr(13)                                                          'TotCreditosFecp
                    SQL = SQL + MSqlNum(TxtOutCredFecp) + "                     ," + Chr(13)                                                          'OutCredFecp
                    SQL = SQL + MSqlNum(TxtSldDevAntFecp) + "                   ," + Chr(13)                                                          'SldDevAntFecp
                    SQL = SQL + MSqlNum(TxtDeducoesFecp) + "                    ," + Chr(13)                                                          'DeducoesFecp
                    SQL = SQL + MSqlNum(TxtRecolFecp) + "                       ," + Chr(13)                                                          'RecolFecp
                    SQL = SQL + MSqlNum(TxtSldCredTransportarFecp) + "          ," + Chr(13)                                                          'SldCredTransportarFecp
                    SQL = SQL + MSqlNum(TxtDebEspFecp) + "                      ," + Chr(13)                                                          'DebEspFecp
                    SQL = SQL + MSqlNum(LblSldDevTransportarDifal) + "          ," + Chr(13)                                                          'SldDevTransportarDifal
                    SQL = SQL + MSqlNum(LblSldDevTransportarFecp) + "           )" + Chr(13)                                                          'SldDevTransportarFecp
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblCons = Nothing
                TblConsDebito.MoveNext
            Wend
        End If
        Set TblConsDebito = Nothing
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
1000
    '*****************************************************************************************************************************
    Calcular
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Hide
    MsgBox "Sucesso ...", , "Atenção !!!"
    Me.Show: DoEvents
    '*****************************************************************************************************************************
    CmdFiltrar.Enabled = True
    CmdGravarOk.Enabled = True
    CmdImpOk.Enabled = True
    CmdImpCancel.Enabled = True
    '*****************************************************************************************************************************
    TxtUf.SetFocus
End Sub
Private Sub TxtUf_GotFocus()
    TxtUf = EmpresaUF
    TxtUf.SelStart = 0
    TxtUf.SelLength = Len(TxtUf)
    TxtUf.BackColor = &H80000016
End Sub
Private Sub TxtUF_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUF_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUF_LostFocus()
    TxtUf.BackColor = &H80000005
    MensStatusBar ""
    Ler_Tabela
End Sub
Private Sub TxtCodigoReceita_GotFocus()
    TxtCodigoReceita.SelStart = 0
    TxtCodigoReceita.SelLength = Len(TxtCodigoReceita)
    TxtCodigoReceita.BackColor = &H80000016
End Sub
Private Sub TxtCodigoReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigoReceita_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtCodigoReceita_LostFocus()
    TxtCodigoReceita.BackColor = &H80000005
    If Len(TxtCodigoReceita) <> 0 Then
        If Len(TxtCodigoReceita) = 0 Then TxtCodigoReceita.SetFocus
    End If
    SQL = " UPDATE LivSaldoApuDifal SET" + Chr(13)
    SQL = SQL + " CodigoReceita = " + MSqlStr(TxtCodigoReceita) + " " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   UF      = " + MSqlStr(TxtUf)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtSldCredAntDifal_GotFocus()
    TxtSldCredAntDifal.SelStart = 0
    TxtSldCredAntDifal.SelLength = Len(TxtSldCredAntDifal)
    TxtSldCredAntDifal.BackColor = &H80000016
End Sub
Private Sub TxtSldCredAntDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldCredAntDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldCredAntDifal_LostFocus()
    TxtSldCredAntDifal.BackColor = &H80000005
    TxtSldCredAntDifal = MVal(TxtSldCredAntDifal)
    If Len(TxtSldCredAntDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldCredAntDifal: Mascara: TxtSldCredAntDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtTotDebitosDifal_GotFocus()
    TxtTotDebitosDifal.SelStart = 0
    TxtTotDebitosDifal.SelLength = Len(TxtTotDebitosDifal)
    TxtTotDebitosDifal.BackColor = &H80000016
End Sub
Private Sub TxtTotDebitosDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotDebitosDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotDebitosDifal_LostFocus()
    TxtTotDebitosDifal.BackColor = &H80000005
    TxtTotDebitosDifal = MVal(TxtTotDebitosDifal)
    If Len(TxtTotDebitosDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotDebitosDifal: Mascara: TxtTotDebitosDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtOutDebDifal_GotFocus()
    TxtOutDebDifal.SelStart = 0
    TxtOutDebDifal.SelLength = Len(TxtOutDebDifal)
    TxtOutDebDifal.BackColor = &H80000016
End Sub
Private Sub TxtOutDebDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutDebDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutDebDifal_LostFocus()
    TxtOutDebDifal.BackColor = &H80000005
    TxtOutDebDifal = MVal(TxtOutDebDifal)
    If Len(TxtOutDebDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutDebDifal: Mascara: TxtOutDebDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtTotCreditosDifal_GotFocus()
    TxtTotCreditosDifal.SelStart = 0
    TxtTotCreditosDifal.SelLength = Len(TxtTotCreditosDifal)
    TxtTotCreditosDifal.BackColor = &H80000016
End Sub
Private Sub TxtTotCreditosDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotCreditosDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotCreditosDifal_LostFocus()
    TxtTotCreditosDifal.BackColor = &H80000005
    TxtTotCreditosDifal = MVal(TxtTotCreditosDifal)
    If Len(TxtTotCreditosDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotCreditosDifal: Mascara: TxtTotCreditosDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtOutCredDifal_GotFocus()
    TxtOutCredDifal.SelStart = 0
    TxtOutCredDifal.SelLength = Len(TxtOutCredDifal)
    TxtOutCredDifal.BackColor = &H80000016
End Sub
Private Sub TxtOutCredDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutCredDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutCredDifal_LostFocus()
    TxtOutCredDifal.BackColor = &H80000005
    TxtOutCredDifal = MVal(TxtOutCredDifal)
    If Len(TxtOutCredDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutCredDifal: Mascara: TxtOutCredDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtSldDevAntDifal_GotFocus()
    TxtSldDevAntDifal.SelStart = 0
    TxtSldDevAntDifal.SelLength = Len(TxtSldDevAntDifal)
    TxtSldDevAntDifal.BackColor = &H80000016
End Sub
Private Sub TxtSldDevAntDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldDevAntDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldDevAntDifal_LostFocus()
    TxtSldDevAntDifal.BackColor = &H80000005
    TxtSldDevAntDifal = MVal(TxtSldDevAntDifal)
    If Len(TxtSldDevAntDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldDevAntDifal: Mascara: TxtSldDevAntDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtDeducoesDifal_GotFocus()
    TxtDeducoesDifal.SelStart = 0
    TxtDeducoesDifal.SelLength = Len(TxtDeducoesDifal)
    TxtDeducoesDifal.BackColor = &H80000016
End Sub
Private Sub TxtDeducoesDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDeducoesDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDeducoesDifal_LostFocus()
    TxtDeducoesDifal.BackColor = &H80000005
    TxtDeducoesDifal = MVal(TxtDeducoesDifal)
    If Len(TxtDeducoesDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDeducoesDifal: Mascara: TxtDeducoesDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtRecolDifal_GotFocus()
    TxtRecolDifal.SelStart = 0
    TxtRecolDifal.SelLength = Len(TxtRecolDifal)
    TxtRecolDifal.BackColor = &H80000016
End Sub
Private Sub TxtRecolDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRecolDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecolDifal_LostFocus()
    TxtRecolDifal.BackColor = &H80000005
    TxtRecolDifal = MVal(TxtRecolDifal)
    If Len(TxtRecolDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtRecolDifal: Mascara: TxtRecolDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtSldCredTransportarDifal_GotFocus()
    TxtSldCredTransportarDifal.SelStart = 0
    TxtSldCredTransportarDifal.SelLength = Len(TxtSldCredTransportarDifal)
    TxtSldCredTransportarDifal.BackColor = &H80000016
End Sub
Private Sub TxtSldCredTransportarDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldCredTransportarDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldCredTransportarDifal_LostFocus()
    TxtSldCredTransportarDifal.BackColor = &H80000005
    TxtSldCredTransportarDifal = MVal(TxtSldCredTransportarDifal)
    If Len(TxtSldCredTransportarDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldCredTransportarDifal: Mascara: TxtSldCredTransportarDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtDebEspDifal_GotFocus()
    TxtDebEspDifal.SelStart = 0
    TxtDebEspDifal.SelLength = Len(TxtDebEspDifal)
    TxtDebEspDifal.BackColor = &H80000016
End Sub
Private Sub TxtDebEspDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebEspDifal_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebEspDifal_LostFocus()
    TxtDebEspDifal.BackColor = &H80000005
    TxtDebEspDifal = MVal(TxtDebEspDifal)
    If Len(TxtDebEspDifal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDebEspDifal: Mascara: TxtDebEspDifal = MascRet
        Calcular
    End If
End Sub
Private Sub TxtSldCredAntFecp_GotFocus()
    TxtSldCredAntFecp.SelStart = 0
    TxtSldCredAntFecp.SelLength = Len(TxtSldCredAntFecp)
    TxtSldCredAntFecp.BackColor = &H80000016
End Sub
Private Sub TxtSldCredAntFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldCredAntFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldCredAntFecp_LostFocus()
    TxtSldCredAntFecp.BackColor = &H80000005
    TxtSldCredAntFecp = MVal(TxtSldCredAntFecp)
    If Len(TxtSldCredAntFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldCredAntFecp: Mascara: TxtSldCredAntFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtTotDebitosFecp_GotFocus()
    TxtTotDebitosFecp.SelStart = 0
    TxtTotDebitosFecp.SelLength = Len(TxtTotDebitosFecp)
    TxtTotDebitosFecp.BackColor = &H80000016
End Sub
Private Sub TxtTotDebitosFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotDebitosFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotDebitosFecp_LostFocus()
    TxtTotDebitosFecp.BackColor = &H80000005
    TxtTotDebitosFecp = MVal(TxtTotDebitosFecp)
    If Len(TxtTotDebitosFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotDebitosFecp: Mascara: TxtTotDebitosFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtOutDebFecp_GotFocus()
    TxtOutDebFecp.SelStart = 0
    TxtOutDebFecp.SelLength = Len(TxtOutDebFecp)
    TxtOutDebFecp.BackColor = &H80000016
End Sub
Private Sub TxtOutDebFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutDebFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutDebFecp_LostFocus()
    TxtOutDebFecp.BackColor = &H80000005
    TxtOutDebFecp = MVal(TxtOutDebFecp)
    If Len(TxtOutDebFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutDebFecp: Mascara: TxtOutDebFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtTotCreditosFecp_GotFocus()
    TxtTotCreditosFecp.SelStart = 0
    TxtTotCreditosFecp.SelLength = Len(TxtTotCreditosFecp)
    TxtTotCreditosFecp.BackColor = &H80000016
End Sub
Private Sub TxtTotCreditosFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTotCreditosFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTotCreditosFecp_LostFocus()
    TxtTotCreditosFecp.BackColor = &H80000005
    TxtTotCreditosFecp = MVal(TxtTotCreditosFecp)
    If Len(TxtTotCreditosFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtTotCreditosFecp: Mascara: TxtTotCreditosFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtOutCredFecp_GotFocus()
    TxtOutCredFecp.SelStart = 0
    TxtOutCredFecp.SelLength = Len(TxtOutCredFecp)
    TxtOutCredFecp.BackColor = &H80000016
End Sub
Private Sub TxtOutCredFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOutCredFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOutCredFecp_LostFocus()
    TxtOutCredFecp.BackColor = &H80000005
    TxtOutCredFecp = MVal(TxtOutCredFecp)
    If Len(TxtOutCredFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtOutCredFecp: Mascara: TxtOutCredFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtSldDevAntFecp_GotFocus()
    TxtSldDevAntFecp.SelStart = 0
    TxtSldDevAntFecp.SelLength = Len(TxtSldDevAntFecp)
    TxtSldDevAntFecp.BackColor = &H80000016
End Sub
Private Sub TxtSldDevAntFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldDevAntFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldDevAntFecp_LostFocus()
    TxtSldDevAntFecp.BackColor = &H80000005
    TxtSldDevAntFecp = MVal(TxtSldDevAntFecp)
    If Len(TxtSldDevAntFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldDevAntFecp: Mascara: TxtSldDevAntFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtDeducoesFecp_GotFocus()
    TxtDeducoesFecp.SelStart = 0
    TxtDeducoesFecp.SelLength = Len(TxtDeducoesFecp)
    TxtDeducoesFecp.BackColor = &H80000016
End Sub
Private Sub TxtDeducoesFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDeducoesFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDeducoesFecp_LostFocus()
    TxtDeducoesFecp.BackColor = &H80000005
    TxtDeducoesFecp = MVal(TxtDeducoesFecp)
    If Len(TxtDeducoesFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDeducoesFecp: Mascara: TxtDeducoesFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtRecolFecp_GotFocus()
    TxtRecolFecp.SelStart = 0
    TxtRecolFecp.SelLength = Len(TxtRecolFecp)
    TxtRecolFecp.BackColor = &H80000016
End Sub
Private Sub TxtRecolFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRecolFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecolFecp_LostFocus()
    TxtRecolFecp.BackColor = &H80000005
    TxtRecolFecp = MVal(TxtRecolFecp)
    If Len(TxtRecolFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtRecolFecp: Mascara: TxtRecolFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtSldCredTransportarFecp_GotFocus()
    TxtSldCredTransportarFecp.SelStart = 0
    TxtSldCredTransportarFecp.SelLength = Len(TxtSldCredTransportarFecp)
    TxtSldCredTransportarFecp.BackColor = &H80000016
End Sub
Private Sub TxtSldCredTransportarFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSldCredTransportarFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSldCredTransportarFecp_LostFocus()
    TxtSldCredTransportarFecp.BackColor = &H80000005
    TxtSldCredTransportarFecp = MVal(TxtSldCredTransportarFecp)
    If Len(TxtSldCredTransportarFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSldCredTransportarFecp: Mascara: TxtSldCredTransportarFecp = MascRet
        Calcular
    End If
End Sub
Private Sub TxtDebEspFecp_GotFocus()
    TxtDebEspFecp.SelStart = 0
    TxtDebEspFecp.SelLength = Len(TxtDebEspFecp)
    TxtDebEspFecp.BackColor = &H80000016
End Sub
Private Sub TxtDebEspFecp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebEspFecp_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdGravarOk.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebEspFecp_LostFocus()
    TxtDebEspFecp.BackColor = &H80000005
    TxtDebEspFecp = MVal(TxtDebEspFecp)
    If Len(TxtDebEspFecp) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDebEspFecp: Mascara: TxtDebEspFecp = MascRet
        Calcular
    End If
End Sub
Private Sub Calcular()
    '********************************************************************************************************************
    TxtRecolDifal = PFormat(MVal(TxtSldDevAntDifal) - MVal(TxtDeducoesDifal), "999999999999#,##")
    '********************************************************************************************************************
    SldDevedor = 0
    SldDevedor = SldDevedor + MVal(TxtSldDevAntDifal)
    SldDevedor = SldDevedor + MVal(TxtTotDebitosDifal)
    SldDevedor = SldDevedor + MVal(TxtOutDebDifal)
    SldDevedor = SldDevedor + MVal(TxtDebEspDifal)
    SldDevedor = SldDevedor - MVal(TxtSldCredAntDifal)
    SldDevedor = SldDevedor - MVal(TxtTotCreditosDifal)
    SldDevedor = SldDevedor - MVal(TxtOutCredDifal)
    SldDevedor = SldDevedor - MVal(TxtDeducoesDifal)
    SldDevedor = SldDevedor - MVal(TxtRecolDifal)
    '********************************************************************************************************************
    SldDevedor = Round(SldDevedor, 2)
    '********************************************************************************************************************
    If SldDevedor <= 0 Then
        TxtSldCredTransportarDifal = PFormat(Abs(SldDevedor), "999999999999#,##")
        LblSldDevTransportarDifal = PFormat(0, "999999999999#,##")
    Else
        TxtSldCredTransportarDifal = PFormat(0, "999999999999#,##")
        LblSldDevTransportarDifal = PFormat(SldDevedor, "999999999999#,##")
    End If
    '********************************************************************************************************************
    '********************************************************************************************************************
    '********************************************************************************************************************
    TxtRecolFecp = PFormat(MVal(TxtSldDevAntFecp) - MVal(TxtDeducoesFecp), "999999999999#,##")
    '********************************************************************************************************************
    SldDevedor = 0
    SldDevedor = SldDevedor + MVal(TxtSldDevAntFecp)
    SldDevedor = SldDevedor + MVal(TxtTotDebitosFecp)
    SldDevedor = SldDevedor + MVal(TxtOutDebFecp)
    SldDevedor = SldDevedor + MVal(TxtDebEspFecp)
    SldDevedor = SldDevedor - MVal(TxtSldCredAntFecp)
    SldDevedor = SldDevedor - MVal(TxtTotCreditosFecp)
    SldDevedor = SldDevedor - MVal(TxtOutCredFecp)
    SldDevedor = SldDevedor - MVal(TxtDeducoesFecp)
    SldDevedor = SldDevedor - MVal(TxtRecolFecp)
    '********************************************************************************************************************
    SldDevedor = Round(SldDevedor, 2)
    '********************************************************************************************************************
    If SldDevedor <= 0 Then
        TxtSldCredTransportarFecp = PFormat(Abs(SldDevedor), "999999999999#,##")
        LblSldDevTransportarFecp = PFormat(0, "999999999999#,##")
    Else
        TxtSldCredTransportarFecp = PFormat(0, "999999999999#,##")
        LblSldDevTransportarFecp = PFormat(SldDevedor, "999999999999#,##")
    End If
    '********************************************************************************************************************
End Sub
Private Sub LimpaCampos()
    TxtCodigoReceita = ""
    TxtSldCredAntDifal = "0,00"
    TxtTotDebitosDifal = "0,00"
    TxtOutDebDifal = "0,00"
    TxtTotCreditosDifal = "0,00"
    TxtOutCredDifal = "0,00"
    TxtSldDevAntDifal = "0,00"
    TxtDeducoesDifal = "0,00"
    TxtRecolDifal = "0,00"
    TxtSldCredTransportarDifal = "0,00"
    TxtDebEspDifal = "0,00"
    LblSldDevTransportarDifal = "0,00"
    TxtSldCredAntFecp = "0,00"
    TxtTotDebitosFecp = "0,00"
    TxtOutDebFecp = "0,00"
    TxtTotCreditosFecp = "0,00"
    TxtOutCredFecp = "0,00"
    TxtSldDevAntFecp = "0,00"
    TxtDeducoesFecp = "0,00"
    TxtRecolFecp = "0,00"
    TxtSldCredTransportarFecp = "0,00"
    TxtDebEspFecp = "0,00"
    LblSldDevTransportarFecp = "0,00"
End Sub
Private Sub Ler_Tabela()
    If Trim(TxtUf) = "" Then Exit Sub
    '*******************************************************
    SQL = " SELECT * FROM LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   UF      = " + MSqlStr(TxtUf)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '*******************************************************
    If Not (TblCons.EOF) Then
        TxtCodigoReceita = MNull(TblCons("CodigoReceita"))
        TxtSldCredAntDifal = PFormat(TblCons("SldCredAntDifal"), "999999999999#,##")
        TxtTotDebitosDifal = PFormat(TblCons("TotDebitosDifal"), "999999999999#,##")
        TxtOutDebDifal = PFormat(TblCons("OutDebDifal"), "999999999999#,##")
        TxtTotCreditosDifal = PFormat(TblCons("TotCreditosDifal"), "999999999999#,##")
        TxtOutCredDifal = PFormat(TblCons("OutCredDifal"), "999999999999#,##")
        TxtSldDevAntDifal = PFormat(TblCons("SldDevAntDifal"), "999999999999#,##")
        TxtDeducoesDifal = PFormat(TblCons("DeducoesDifal"), "999999999999#,##")
        TxtRecolDifal = PFormat(TblCons("RecolDifal"), "999999999999#,##")
        TxtSldCredTransportarDifal = PFormat(TblCons("SldCredTransportarDifal"), "999999999999#,##")
        TxtDebEspDifal = PFormat(TblCons("DebEspDifal"), "999999999999#,##")
        LblSldDevTransportarDifal = PFormat(TblCons("SldDevTransportarDifal"), "999999999999#,##")
        TxtSldCredAntFecp = PFormat(TblCons("SldCredAntFecp"), "999999999999#,##")
        TxtTotDebitosFecp = PFormat(TblCons("TotDebitosFecp"), "999999999999#,##")
        TxtOutDebFecp = PFormat(TblCons("OutDebFecp"), "999999999999#,##")
        TxtTotCreditosFecp = PFormat(TblCons("TotCreditosFecp"), "999999999999#,##")
        TxtOutCredFecp = PFormat(TblCons("OutCredFecp"), "999999999999#,##")
        TxtSldDevAntFecp = PFormat(TblCons("SldDevAntFecp"), "999999999999#,##")
        TxtDeducoesFecp = PFormat(TblCons("DeducoesFecp"), "999999999999#,##")
        TxtRecolFecp = PFormat(TblCons("RecolFecp"), "999999999999#,##")
        TxtSldCredTransportarFecp = PFormat(TblCons("SldCredTransportarFecp"), "999999999999#,##")
        TxtDebEspFecp = PFormat(TblCons("DebEspFecp"), "999999999999#,##")
        LblSldDevTransportarFecp = PFormat(TblCons("SldDevTransportarFecp"), "999999999999#,##")
    Else
        '*******************************************************
        MsgBox "Sem Movimento ou" + Chr(13) + "Sem Importação", vbExclamation, "Atenção !!!"
        '*******************************************************
        TxtSldCredAntDifal = PFormat(0, "999999999999#,##")
        TxtTotDebitosDifal = PFormat(0, "999999999999#,##")
        TxtOutDebDifal = PFormat(0, "999999999999#,##")
        TxtTotCreditosDifal = PFormat(0, "999999999999#,##")
        TxtOutCredDifal = PFormat(0, "999999999999#,##")
        TxtSldDevAntDifal = PFormat(0, "999999999999#,##")
        TxtDeducoesDifal = PFormat(0, "999999999999#,##")
        TxtRecolDifal = PFormat(0, "999999999999#,##")
        TxtSldCredTransportarDifal = PFormat(0, "999999999999#,##")
        TxtDebEspDifal = PFormat(0, "999999999999#,##")
        LblSldDevTransportarDifal = PFormat(0, "999999999999#,##")
        TxtSldCredAntFecp = PFormat(0, "999999999999#,##")
        TxtTotDebitosFecp = PFormat(0, "999999999999#,##")
        TxtOutDebFecp = PFormat(0, "999999999999#,##")
        TxtTotCreditosFecp = PFormat(0, "999999999999#,##")
        TxtOutCredFecp = PFormat(0, "999999999999#,##")
        TxtSldDevAntFecp = PFormat(0, "999999999999#,##")
        TxtDeducoesFecp = PFormat(0, "999999999999#,##")
        TxtRecolFecp = PFormat(0, "999999999999#,##")
        TxtSldCredTransportarFecp = PFormat(0, "999999999999#,##")
        TxtDebEspFecp = PFormat(0, "999999999999#,##")
        LblSldDevTransportarFecp = PFormat(0, "999999999999#,##")
    End If
    '*******************************************************
    Set TblCons = Nothing
    '*******************************************************
    Calcular
End Sub
Private Sub CmdGravarOk_Click()
    If Trim(TxtUf) = "" Then
        TxtUf.SetFocus
        Exit Sub
    End If
    If Trim(TxtCodigoReceita) = "" Then
        TxtCodigoReceita.SetFocus
        Exit Sub
    End If
    '*******************************************************
    SQL = " DELETE LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   UF      = " + MSqlStr(TxtUf)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = " INSERT INTO  LivSaldoApuDifal (" + Chr(13)
    SQL = SQL + " Empresa                    , " + Chr(13)
    SQL = SQL + " MesAno                     , " + Chr(13)
    SQL = SQL + " UF                         , " + Chr(13)
    SQL = SQL + " CodigoReceita              , " + Chr(13)
    SQL = SQL + " SldCredAntDifal            , " + Chr(13)
    SQL = SQL + " TotDebitosDifal            , " + Chr(13)
    SQL = SQL + " OutDebDifal                , " + Chr(13)
    SQL = SQL + " TotCreditosDifal           , " + Chr(13)
    SQL = SQL + " OutCredDifal               , " + Chr(13)
    SQL = SQL + " SldDevAntDifal             , " + Chr(13)
    SQL = SQL + " DeducoesDifal              , " + Chr(13)
    SQL = SQL + " RecolDifal                 , " + Chr(13)
    SQL = SQL + " SldCredTransportarDifal    , " + Chr(13)
    SQL = SQL + " DebEspDifal                , " + Chr(13)
    SQL = SQL + " SldDevTransportarDifal     , " + Chr(13)
    SQL = SQL + " SldCredAntFecp             , " + Chr(13)
    SQL = SQL + " TotDebitosFecp             , " + Chr(13)
    SQL = SQL + " OutDebFecp                 , " + Chr(13)
    SQL = SQL + " TotCreditosFecp            , " + Chr(13)
    SQL = SQL + " OutCredFecp                , " + Chr(13)
    SQL = SQL + " SldDevAntFecp              , " + Chr(13)
    SQL = SQL + " DeducoesFecp               , " + Chr(13)
    SQL = SQL + " RecolFecp                  , " + Chr(13)
    SQL = SQL + " SldCredTransportarFecp     , " + Chr(13)
    SQL = SQL + " DebEspFecp                 , " + Chr(13)
    SQL = SQL + " SldDevTransportarFecp      ) " + Chr(13)
    SQL = SQL + " VALUES             ( " + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "             , " + Chr(13)
    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
    SQL = SQL + MSqlStr(TxtUf) + "                             , " + Chr(13)
    SQL = SQL + MSqlStr(TxtCodigoReceita) + "                  , " + Chr(13)
    SQL = SQL + MSqlNum(TxtSldCredAntDifal) + "                , " + Chr(13)
    SQL = SQL + MSqlNum(TxtTotDebitosDifal) + "                ," + Chr(13)
    SQL = SQL + MSqlNum(TxtOutDebDifal) + "                    ," + Chr(13)
    SQL = SQL + MSqlNum(TxtTotCreditosDifal) + "               ," + Chr(13)
    SQL = SQL + MSqlNum(TxtOutCredDifal) + "                   ," + Chr(13)
    SQL = SQL + MSqlNum(TxtSldDevAntDifal) + "                 ," + Chr(13)
    SQL = SQL + MSqlNum(TxtDeducoesDifal) + "                  ," + Chr(13)
    SQL = SQL + MSqlNum(TxtRecolDifal) + "                     ," + Chr(13)
    SQL = SQL + MSqlNum(TxtSldCredTransportarDifal) + "        ," + Chr(13)
    SQL = SQL + MSqlNum(TxtDebEspDifal) + "                    ," + Chr(13)
    SQL = SQL + MSqlNum(LblSldDevTransportarDifal) + "         ," + Chr(13)
    SQL = SQL + MSqlNum(TxtSldCredAntFecp) + "                 ," + Chr(13)
    SQL = SQL + MSqlNum(TxtTotDebitosFecp) + "                 ," + Chr(13)
    SQL = SQL + MSqlNum(TxtOutDebFecp) + "                     ," + Chr(13)
    SQL = SQL + MSqlNum(TxtTotCreditosFecp) + "                ," + Chr(13)
    SQL = SQL + MSqlNum(TxtOutCredFecp) + "                    ," + Chr(13)
    SQL = SQL + MSqlNum(TxtSldDevAntFecp) + "                  ," + Chr(13)
    SQL = SQL + MSqlNum(TxtDeducoesFecp) + "                   ," + Chr(13)
    SQL = SQL + MSqlNum(TxtRecolFecp) + "                      ," + Chr(13)
    SQL = SQL + MSqlNum(TxtSldCredTransportarFecp) + "         ," + Chr(13)
    SQL = SQL + MSqlNum(TxtDebEspFecp) + "                     ," + Chr(13)
    SQL = SQL + MSqlNum(LblSldDevTransportarFecp) + "          )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    Me.Hide
    MsgBox "Gravado com Sucesso ...", vbExclamation, "Atenção  ! ! !"
    Me.Show: DoEvents
    '*******************************************************
    LimpaCampos
    '*******************************************************
    TxtUf.SetFocus
End Sub
Private Sub CmdImpOK_Click()
    Screen.MousePointer = vbHourglass
    '*******************************************************
    SQL = " DROP TABLE LivSaldoApuDifalRel" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    SQL = " CREATE TABLE LivSaldoApuDifalRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM LivSaldoApuDifal" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "LivApuDifalFecp.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Cadastro de CadMunicipio"
    Imprimir.Action = 1
    '*******************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


