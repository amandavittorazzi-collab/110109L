VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelFinFluxoCaixasStp 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Fluxo de Caixa"
   ClientHeight    =   6405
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
   Icon            =   "FrmRelFinFluxoCaixasStp.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6570
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11589
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.Frame Frame1 
         Height          =   1250
         Left            =   90
         TabIndex        =   55
         Top             =   5100
         Width           =   5505
         Begin VB.CheckBox ChkFinFluxoRecRel 
            Caption         =   "Análitico dos Docs.a Receber"
            Height          =   225
            Left            =   100
            TabIndex        =   47
            Top             =   550
            Width           =   2550
         End
         Begin VB.CheckBox ChkFinFluxoRecAtrRel 
            Caption         =   "Análitico dos Docs.Atrasados"
            Height          =   225
            Left            =   100
            TabIndex        =   48
            Top             =   950
            Width           =   2550
         End
         Begin VB.CheckBox ChkFinFluxoCheRel 
            Caption         =   "Análitico dos Cheques a Receber"
            Height          =   225
            Left            =   2650
            TabIndex        =   49
            Top             =   180
            Width           =   2750
         End
         Begin VB.CheckBox ChkFinFluxoAprRel 
            Caption         =   "Análitico dos Doc.a Apresentar"
            Height          =   225
            Left            =   2650
            TabIndex        =   50
            Top             =   550
            Width           =   2750
         End
         Begin VB.CheckBox ChkFinFluxoCapRel 
            Caption         =   "Análitico dos Docs.a Pagar"
            Height          =   225
            Left            =   2650
            TabIndex        =   51
            Top             =   950
            Width           =   2750
         End
         Begin VB.CheckBox ChkFinFluxoCaixaPer 
            Caption         =   "Análise Geral do Período"
            Height          =   225
            Left            =   100
            TabIndex        =   46
            Top             =   180
            Width           =   2550
         End
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   9150
         Picture         =   "FrmRelFinFluxoCaixasStp.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   53
         Top             =   6000
         Width           =   2100
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   5850
         Picture         =   "FrmRelFinFluxoCaixasStp.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   6000
         Width           =   2100
      End
      Begin Threed.SSFrame SSFrame4 
         Height          =   1990
         Left            =   5800
         TabIndex        =   24
         Top             =   1950
         Width           =   5500
         _Version        =   65536
         _ExtentX        =   9701
         _ExtentY        =   3510
         _StockProps     =   14
         Caption         =   "CHEQUES/DOCUMENTOS"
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
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   53
            Left            =   5135
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":091E
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   52
            Left            =   4805
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":11E8
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   51
            Left            =   4475
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":1AB2
            Style           =   1  'Graphical
            TabIndex        =   27
            ToolTipText     =   "Classificar"
            Top             =   300
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1260
            Index           =   5
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   26
            Top             =   650
            Width           =   5400
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(5)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   5
            Left            =   50
            TabIndex        =   25
            Top             =   300
            Width           =   4400
         End
      End
      Begin Threed.SSFrame SSFrame3 
         Height          =   3405
         Left            =   90
         TabIndex        =   7
         Top             =   1695
         Width           =   5505
         _Version        =   65536
         _ExtentX        =   9710
         _ExtentY        =   6006
         _StockProps     =   14
         Caption         =   "RECEBER/DOCUMENTOS"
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
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1260
            Index           =   3
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   14
            Top             =   2050
            Width           =   5400
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   4475
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":237C
            Style           =   1  'Graphical
            TabIndex        =   15
            ToolTipText     =   "Classificar"
            Top             =   1700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   4805
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":2C46
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   1700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   5135
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":3510
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   1700
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   5135
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":3DDA
            Style           =   1  'Graphical
            TabIndex        =   12
            ToolTipText     =   "Filtrar"
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   4805
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":46A4
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   4475
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":4F6E
            Style           =   1  'Graphical
            TabIndex        =   10
            ToolTipText     =   "Classificar"
            Top             =   300
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   2
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   9
            Top             =   650
            Width           =   5400
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(3)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   3
            Left            =   50
            TabIndex        =   13
            Top             =   1700
            Width           =   4400
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(2)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   2
            Left            =   50
            TabIndex        =   8
            Top             =   300
            Width           =   4400
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   1740
         Left            =   5800
         TabIndex        =   18
         Top             =   180
         Width           =   5500
         _Version        =   65536
         _ExtentX        =   9701
         _ExtentY        =   3069
         _StockProps     =   14
         Caption         =   "BANCOS"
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
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   4
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   20
            Top             =   650
            Width           =   5400
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   41
            Left            =   4475
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":5838
            Style           =   1  'Graphical
            TabIndex        =   21
            ToolTipText     =   "Classificar"
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   42
            Left            =   4805
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":6102
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   43
            Left            =   5135
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":69CC
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   300
            Width           =   320
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(4)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   4
            Left            =   50
            TabIndex        =   19
            Top             =   300
            Width           =   4400
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   2070
         Left            =   5820
         TabIndex        =   30
         Top             =   3900
         Width           =   5505
         _Version        =   65536
         _ExtentX        =   9710
         _ExtentY        =   3651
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
         Begin VB.CheckBox ChkDias 
            Height          =   315
            Left            =   4650
            TabIndex        =   43
            Top             =   1350
            Width           =   225
         End
         Begin VB.CheckBox ChkFinalSemana 
            Caption         =   "Fluxo Direto S/Final Semana"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   285
            Left            =   3360
            TabIndex        =   45
            Top             =   1740
            Width           =   2100
         End
         Begin VB.CheckBox ChkContabil 
            Caption         =   "Padrão Contabil   [D]Positivo [C]Negativo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   285
            Left            =   120
            TabIndex        =   44
            Top             =   1740
            Value           =   1  'Checked
            Width           =   2985
         End
         Begin VB.TextBox TxtDataBaseMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2055
            MaxLength       =   10
            TabIndex        =   32
            Top             =   165
            Width           =   1150
         End
         Begin VB.TextBox TxtDataBaseMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3705
            MaxLength       =   10
            TabIndex        =   34
            Top             =   165
            Width           =   1150
         End
         Begin VB.TextBox TxtSaldoInicial 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   2580
            Locked          =   -1  'True
            TabIndex        =   36
            Top             =   465
            Width           =   1815
         End
         Begin VB.TextBox TxtPercentual 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   4035
            TabIndex        =   41
            Top             =   1065
            Width           =   830
         End
         Begin VB.TextBox TxtVista 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   3045
            TabIndex        =   39
            Top             =   765
            Width           =   1815
         End
         Begin VB.TextBox TxtDC 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   4515
            Locked          =   -1  'True
            TabIndex        =   37
            Top             =   465
            Width           =   345
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Utilizar D +1 no recebimento referente a Receber :"
            Height          =   210
            Left            =   405
            TabIndex        =   42
            Top             =   1380
            Width           =   3615
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Período :"
            Height          =   210
            Left            =   400
            TabIndex        =   31
            Top             =   165
            Width           =   630
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   210
            Left            =   3375
            TabIndex        =   33
            Top             =   165
            Width           =   90
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Saldos Finais dos Bancos :"
            Height          =   210
            Left            =   400
            TabIndex        =   35
            Top             =   465
            Width           =   1965
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "% a receber dos atrasados a jogar no 1º dia :"
            Height          =   210
            Left            =   400
            TabIndex        =   40
            Top             =   1065
            Width           =   3315
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Previsão Diária-Vendas a Vista :"
            Height          =   210
            Left            =   400
            TabIndex        =   38
            Top             =   765
            Width           =   2355
         End
      End
      Begin Threed.SSFrame SSFrame5 
         Height          =   1500
         Left            =   90
         TabIndex        =   1
         Top             =   180
         Width           =   5500
         _Version        =   65536
         _ExtentX        =   9701
         _ExtentY        =   2646
         _StockProps     =   14
         Caption         =   "EMPRESAS"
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
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   4475
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":7296
            Style           =   1  'Graphical
            TabIndex        =   4
            ToolTipText     =   "Classificar"
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   4805
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":7B60
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   300
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   5135
            Picture         =   "FrmRelFinFluxoCaixasStp.frx":842A
            Style           =   1  'Graphical
            TabIndex        =   6
            ToolTipText     =   "Filtrar"
            Top             =   300
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   780
            Index           =   1
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   3
            Top             =   650
            Width           =   5400
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(1)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   315
            Index           =   1
            Left            =   50
            TabIndex        =   2
            Top             =   300
            Width           =   4400
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   8190
         Top             =   6060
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
      Begin VB.Label LblDisp 
         Alignment       =   2  'Center
         BackColor       =   &H00E3FDFB&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   90
         TabIndex        =   54
         Top             =   5160
         Width           =   5475
      End
      Begin VB.Image ImgLista 
         Height          =   270
         Index           =   1
         Left            =   5610
         Picture         =   "FrmRelFinFluxoCaixasStp.frx":8CF4
         Stretch         =   -1  'True
         Top             =   5850
         Visible         =   0   'False
         Width           =   270
      End
      Begin VB.Image ImgLista 
         Height          =   270
         Index           =   0
         Left            =   5595
         Picture         =   "FrmRelFinFluxoCaixasStp.frx":95BE
         Stretch         =   -1  'True
         Top             =   6090
         Visible         =   0   'False
         Width           =   270
      End
   End
End
Attribute VB_Name = "FrmRelFinFluxoCaixasStp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************************************************************
Dim A
'*********************************************************************************************************************************
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'*********************************************************************************************************************************
Dim ListaClass(6) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(6) As Integer
Dim LstMax As Integer
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim Titulo As String
'****************************************************************************************************************************
Dim TabDocumento As String
Dim TabCheque As String
Dim TabChequeEmp As String
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show: DoEvents
    DoEvents
    CmdImpOK.Enabled = False
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
       TabDocumento = "CartDocumento"
       TabCheque = "CobDoc"
       TabChequeEmp = "Loja"
    Else
       TabDocumento = "RecDocumento"
       TabCheque = "RecCheque"
       TabChequeEmp = "Empresa"
    End If
    Analisar
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":        LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Espécie":        LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Local":          LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Grupo":          LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Espécie":        LstTam(LstMax) = 2
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    Analisar
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
Private Sub Analisar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Dim OkLog As Boolean
    Dim OkSel As Boolean
    '****************************************************************************************************************************
    OkLog = False
    Arq = CaminhoRelatorio + "Fluxo.Log"
    If ArquivExiste(Arq) Then OkLog = True
    If OkLog = True Then
        Open Arq For Input As #1
        Line Input #1, WW: TxtVista = Mid(WW, 50)
        Line Input #1, WW: TxtPercentual = Mid(WW, 50)
        Line Input #1, WW: ChkDias.Value = Mid(WW, 50)
        Close #1
    Else
        TxtVista = "0,00"
        TxtPercentual = "100"
        TxtDias = "1"
    End If
    '****************************************************************************************************************************
    TxtDataBaseMin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtDataBaseMax = Format(TblWorkEmp("Data") + 30, "DD/MM/YYYY")
    '****************************************************************************************************************************
    CarregaSaldo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    For A = LstMax To 1 Step -1
        If Index = A Then Exit For
        Lista(A).Clear
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False
        CmdLista(A * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).ToolTipText = "Classificar"
        CmdLista(A * 10 + 2).ToolTipText = "Todos"
        CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(A).BackColor = &H8000000F
    Next A
End Function
Private Sub Lista_DblClick(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    If LstIndex < 0 Then Exit Sub
    LstTop = Lista(Index).TopIndex
    If Lista(Index).Selected(LstIndex) = True Then
        Lista(Index).Selected(LstIndex) = False
    Else
        Lista(Index).Selected(LstIndex) = True
    End If
    Lista(Index).TopIndex = LstTop
End Sub
Private Sub Lista_Click(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
    CmdImpOK.Enabled = False
End Sub
Private Sub Lista_ItemCheck(Index As Integer, Item As Integer)
    If CmdLista(Index * 10 + 2).ToolTipText = "" Then Exit Sub
    Dim Ok As Boolean
    Ok = False
    ListaClick = True
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Ok = True
            Exit For
        End If
    Next A
    If Ok = True Then
        CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
    Else
        CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
    End If
    If CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture Then
        CmdLista(Index * 10 + 2).ToolTipText = "Todos"
        CmdLista(Index * 10 + 3).Enabled = False
    Else
        CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
        CmdLista(Index * 10 + 3).Enabled = True
    End If
    LimpaLista (Index)
End Sub
Private Sub CmdLista_Click(Indice As Integer)
    If Indice <> 53 Then
       CmdImpOK.Enabled = False
    Else
        CmdImpOK.Enabled = True
        '****************************************************************************************************************************
        SQL = " SELECT SUM(Atual) FROM FinSaldo" + Chr(13)
        SQL = SQL + " WHERE (Banco,Data) IN (" + Chr(13)
        SQL = SQL + "                         SELECT Banco,MAX(Data) FROM FinSaldo" + Chr(13)
        SQL = SQL + "                         WHERE Banco IN (SELECT Codigo FROM CadBanco" + Chr(13)
        SQL = SQL + "                                        " + PLstSel("W", Lista(4), LstTam(4), "R", True, "Grupo") + Chr(13)
        SQL = SQL + "                                        )" + Chr(13)
        SQL = SQL + "                         GROUP BY Banco" + Chr(13)
        SQL = SQL + "                        )" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VrSdoAnterior = TblCons(0)
        Set TblCons = Nothing
        '****************************************************************************************************************************
        TxtDC = "C"
        '****************************************************************************************************************************
        If ChkContabil.Value = 1 Then
           If VrSdoAnterior < 0 Then TxtDC = "D"
        Else
           If VrSdoAnterior < 0 Then TxtDC = "C"
        End If
        TxtSaldoInicial = PFormat(Abs(VrSdoAnterior), "999999999#,##")
    End If
    CmdIndex = Indice Mod 10
    Index = Indice \ 10
    LimpaLista (Index)
    If CmdIndex = 1 Then
        If ListaClass(Index) = False Then
            ListaClass(Index) = True
        Else
            ListaClass(Index) = False
        End If
        CarregaLista (Index)
        Exit Sub
    End If
    If CmdIndex = 2 Then
        Lista(Index).Visible = False
        DoEvents
        If InStr(UCase(CmdLista(Index * 10 + 2).ToolTipText), UCase("Todos")) <> 0 Then
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = True
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
            CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
            CmdLista(Index * 10 + 3).Enabled = True
        Else
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = False
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
            CmdLista(Index * 10 + 2).ToolTipText = "Todos"
            CmdLista(Index * 10 + 3).Enabled = False
        End If
        Lista(Index).Visible = True
        DoEvents
        Exit Sub
    End If
    If CmdIndex = 3 Then
        Dim Itens As Integer
        Itens = 0
        For A = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(A) = True Then
                Itens = Itens + 1
            End If
        Next A
        ListaItem(Index) = Itens
        '************************************************************************************************************************
        '************************************************************************************************************************
        If Itens > 999 Then
            CarregaSqlLdr (Index)
        End If
        CarregaLista (Index + 1)
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = LstMax + 1 Then
        CmdImpOK.Enabled = True
        Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM CadEmpresa V" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Fantasia"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM " + TabDocumento + " A,CobDocTipo V" + Chr(13)
        SQL = SQL + " WHERE A.Especie = V.Codigo" + Chr(13)
        SQL = SQL + " AND   A.Vencimento BETWEEN " + MSqlDat(TxtDataBaseMin) + " AND " + MSqlDat(TxtDataBaseMax) + Chr(13)
        SQL = SQL + " AND   A.Pagamento IS NULL" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "A.Empresa") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 3 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM " + TabDocumento + " A,CadLocCobranca V" + Chr(13)
        SQL = SQL + " WHERE A.Local = V.Codigo" + Chr(13)
        SQL = SQL + " AND   A.Vencimento BETWEEN " + MSqlDat(TxtDataBaseMin) + " AND " + MSqlDat(TxtDataBaseMax) + Chr(13)
        SQL = SQL + " AND   A.Pagamento IS NULL" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "A.Empresa") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "A.Especie") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 4 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadBancoGrupo V" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 5 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " V.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " V.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM " + TabCheque + " A,CobDocTipo V" + Chr(13)
        SQL = SQL + " WHERE A.Especie = V.Codigo" + Chr(13)
        SQL = SQL + " AND   A.Vencimento BETWEEN " + MSqlDat(TxtDataBaseMin) + " AND " + MSqlDat(TxtDataBaseMax) + Chr(13)
        SQL = SQL + " AND   A.Pagamento IS NULL" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "A." + TabChequeEmp) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Codigo," + Chr(13)
        SQL = SQL + " V.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "Não há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
Function CarregaSqlLdr(ByVal Index As Integer)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp" + Chr(13)
    SQL = SQL + " (" + LstNom(Index) + "   VARCHAR2(" + CStr(LstTam(Index)) + "))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "Filtro" + LstNom(Index) + "Tmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '************************************************************************************************************************
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Print #SqlLdrBuf, Trim(Right(Lista(Index).List(A), LstTam(Index)))
        End If
    Next A
    '************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '************************************************************************************************************************
    SQL = " CREATE INDEX IX_" + LstNom(Index) + " ON " + UsuarioOracle + ".Filtro" + LstNom(Index) + "Tmp (" + LstNom(Index) + ") COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    '************************************************************************************************************************
    Screen.MousePointer = 0
    '************************************************************************************************************************
End Function
Private Sub CmdImpOK_Click()
    If TxtSaldoInicial.Text = "" Then TxtSaldoInicial.SetFocus: Exit Sub
    If TxtPercentual.Text = "" Then TxtPercentual.SetFocus: Exit Sub
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + "Fluxo.Log"
    Open Arq For Output As #1
    Print #1, "TxtVista"; Tab(50); TxtVista
    Print #1, "TxtPercentual"; Tab(50); TxtPercentual
    Print #1, "ChkDias"; Tab(50); ChkDias.Value
    Close #1
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Registro      DATE        ," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To LstMax
        '************************************************************************************************************************
        SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
        SQL = SQL + " (Empresa,Registro,Filtro)" + Chr(13)
        SQL = SQL + " VALUES ("
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Left("Empresa:" + PLstSel("T", Lista(A), LstTam(A), "R", True), 2048)) + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabela ..."
    SQL = "DELETE FinSaldoFluxo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Carregando Saldos dos Bancos ..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO FinSaldoFluxo" + Chr(13)
    SQL = SQL + " (Empresa,Semana,Data,Inicial,DebApres,Vista,Prazo,Cheque,Pagar,Final)" + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr("Sem") + "," + Chr(13)
    SQL = SQL + MSqlDat("01/01/2001") + "," + Chr(13)
    If TxtDC = "D" Then
        SQL = SQL + MSqlNum(MVal(TxtSaldoInicial) * -1) + "," + Chr(13)
    Else
        SQL = SQL + MSqlNum(TxtSaldoInicial) + "," + Chr(13)
    End If
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + MSqlNum(0) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DataBase = CDate(TxtDataBaseMin) - 1
    '****************************************************************************************************************************
NovaDataBanco:
    Sem = UCase(Left(Format(DataBase, "Long Date"), 3))
    OkData = True
    If ChkFinalSemana.Value = False And (Sem = "SÁB" Or Sem = "DOM" Or Sem = "SAT" Or Sem = "SUN") Then OkData = False
    If OkData = True Then
        SQL = "SELECT * FROM CadFeriado WHERE Data = " + MSqlDat(DataBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then OkData = False
        Set TblCons = Nothing
    End If
    If OkData = True Then
        SQL = " INSERT INTO FinSaldoFluxo" + Chr(13)
        SQL = SQL + " (Empresa,Semana,Data,Inicial,DebApres,Vista,Prazo,Cheque,Pagar,Final)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlStr(Sem) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataBase) + "," + Chr(13)
        If TxtDC = "D" Then
            SQL = SQL + MSqlNum(MVal(TxtSaldoInicial) * -1) + "," + Chr(13)
        Else
            SQL = SQL + MSqlNum(TxtSaldoInicial) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        If CDate(DataBase) >= CDate(TxtDataBaseMin) Then
            SQL = SQL + MSqlNum(TxtVista) + "," + Chr(13)
        Else
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
        End If
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + "," + Chr(13)
        SQL = SQL + MSqlNum(0) + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    DataBase = CDate(DataBase) + 1
    If CDate(DataBase) <= CDate(TxtDataBaseMax) Then GoTo NovaDataBanco
    '****************************************************************************************************************************
    Me.Caption = "Debitos a Apresentar ..."
    DataBase = CDate(TxtDataBaseMin)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinFluxoAprRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FinFluxoAprRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM FinMovimento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Efetivar <=" + MSqlDat(TxtDataBaseMax) + Chr(13)
    SQL = SQL + " AND   Conciliado IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Efetivar AS Data, Sum(Valor) AS  Valor FROM FinMovimento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Efetivar BETWEEN " + MSqlDat(TxtDataBaseMin) + " AND " + MSqlDat(TxtDataBaseMax) + Chr(13)
    SQL = SQL + " AND   Conciliado IS NULL" + Chr(13)
    SQL = SQL + " GROUP BY Efetivar"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While (TblCons.EOF)
            '****************************************************************************************************************
            SQL = " UPDATE FinSaldoFluxo SET" + Chr(13)
            SQL = SQL + " DebApres = DebApres + " + MSqlNum(TblCons("Valor")) + Chr(13)
            If CDate(TblCons("Data")) < CDate(TxtDataBaseMin) Then
               SQL = SQL + " WHERE Data =" + MSqlDat(TxtDataBaseMin)
            Else
               SQL = SQL + " WHERE Data =" + MSqlDat(TblCons("Data"))
            End If
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    Me.Caption = "Documentos a Receber ..."
    DataBase = CDate(TxtDataBaseMin)
    DataInicialReceber = DataBase
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinFluxoRecRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FinFluxoRecRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM " + TabDocumento + " V" + Chr(13)
    SQL = SQL + " WHERE BcoDescData IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    Sem = UCase(Left(Format(DataBase, "Long Date"), 3))
    If Not (Sem = "SEG" Or Sem = "MON") Or ChkFinalSemana.Value = 1 Then
        MascTip = "##/##/####": MascCpo = Format(DataBase, "DD/MM/YYYY"): Mascara
    Else
        MascTip = "##/##/####": MascCpo = Format(CDate(DataBase) - 2, "DD/MM/YYYY"): Mascara
    End If
    SQL = SQL + " Vencimento BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMax: Mascara
    SQL = SQL + MascRetSql + Chr(13)
    SQL = SQL + " AND Pagamento IS NULL " + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Especie") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Local")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Vencimento, Sum(Valor) AS  Valor FROM " + TabDocumento + " V" + Chr(13)
    SQL = SQL + " WHERE BcoDescData IS NULL" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    Sem = UCase(Left(Format(DataBase, "Long Date"), 3))
    If Not (Sem = "SEG" Or Sem = "MON") Or ChkFinalSemana.Value = 1 Then
        MascTip = "##/##/####": MascCpo = Format(DataBase, "DD/MM/YYYY"): Mascara
    Else
        MascTip = "##/##/####": MascCpo = Format(CDate(DataBase) - 2, "DD/MM/YYYY"): Mascara
    End If
    SQL = SQL + " Vencimento BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMax: Mascara
    SQL = SQL + MascRetSql + Chr(13)
    SQL = SQL + " AND Pagamento IS NULL " + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Especie") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Local")
    '****************************************************************************************************************************
    SQL = SQL + " GROUP BY Vencimento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            DataConta = CDate(TblCons("Vencimento"))
            '********************************************************************************************************************
            '************************************* TESTA FERIADO DO VENCIMENTO **************************************************
            '********************************************************************************************************************
            MascTip = "##/##/####": MascCpo = DataConta: Mascara
            SQL = "SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
            Set TblConsFeriado = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsFeriado.EOF) Then
                DataConta = CDate(DataConta) + 1
            End If
            Set TblConsFeriado = Nothing
            If CDate(DataConta) <= CDate(TxtDataBaseMax) Then
TestaDia:
                Sem = UCase(Left(Format(DataConta, "Long Date"), 3))
                If ChkDias.Value = 1 Then
                    If Sem = "SEG" Or Sem = "MON" Then DataConta = CDate(DataConta) + 1
                    If Sem = "TER" Or Sem = "TUE" Then DataConta = CDate(DataConta) + 1
                    If Sem = "QUA" Or Sem = "WED" Then DataConta = CDate(DataConta) + 1
                    If Sem = "QUI" Or Sem = "THU" Then DataConta = CDate(DataConta) + 1
                    If ChkFinalSemana.Value = False Then
                        If Sem = "SEX" Or Sem = "FRI" Then DataConta = CDate(DataConta) + 3
                        If Sem = "SÁB" Or Sem = "SAT" Then DataConta = CDate(DataConta) + 3
                        If Sem = "DOM" Or Sem = "MON" Then DataConta = CDate(DataConta) + 2
                    Else
                        If Sem = "SEX" Or Sem = "FRI" Then DataConta = CDate(DataConta) + 1
                        If Sem = "SÁB" Or Sem = "SAT" Then DataConta = CDate(DataConta) + 1
                        If Sem = "DOM" Or Sem = "MON" Then DataConta = CDate(DataConta) + 1
                    End If
                Else
                    If Sem = "SEG" Or Sem = "MON" Then DataConta = CDate(DataConta) + 0
                    If Sem = "TER" Or Sem = "TUE" Then DataConta = CDate(DataConta) + 0
                    If Sem = "QUA" Or Sem = "WED" Then DataConta = CDate(DataConta) + 0
                    If Sem = "QUI" Or Sem = "THU" Then DataConta = CDate(DataConta) + 0
                    If Sem = "SEX" Or Sem = "FRI" Then DataConta = CDate(DataConta) + 0
                    If ChkFinalSemana.Value = False Then
                        If Sem = "SÁB" Or Sem = "SAT" Then DataConta = CDate(DataConta) + 2
                        If Sem = "DOM" Or Sem = "MON" Then DataConta = CDate(DataConta) + 1
                    Else
                        If Sem = "SÁB" Or Sem = "SAT" Then DataConta = CDate(DataConta) + 0
                        If Sem = "DOM" Or Sem = "MON" Then DataConta = CDate(DataConta) + 0
                    End If
                End If
                '****************************************************************************************************************
                '********************************* TESTA FERIADO DO DEBITO ******************************************************
                '****************************************************************************************************************
                MascTip = "##/##/####": MascCpo = DataConta: Mascara
                SQL = "SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
                Set TblConsFeriado = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFeriado.EOF) Then
                    DataConta = CDate(DataConta) + 1
                    GoTo TestaDia
                End If
                '****************************************************************************************************************
                Set TblConsFeriado = Nothing
                If CDate(DataConta) <= CDate(TxtDataBaseMax) Then
                    SQL = "SELECT Data FROM FinSaldoFluxo"
                    SQL = SQL + " WHERE "
                    MascTip = "##/##/####": MascCpo = Format(DataConta, "DD/MM/YYYY"): Mascara
                    SQL = SQL + " Data >=" + MascRetSql
                    Set TblConsFluxo = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsFluxo.EOF) Then
                        TblConsFluxo.MoveFirst
                        '********************************************************************************************************
                        SQL = "UPDATE FinSaldoFluxo SET" + Chr(13)
                        If Not (IsNull(TblCons("Valor"))) Then
                            MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                        Else
                            MascTip = "99999999#.##": MascCpo = "0": Mascara
                        End If
                        SQL = SQL + "Prazo = Prazo + " + AspTip + MascRet + AspTip + Chr(13)
                        SQL = SQL + " WHERE "
                        MascTip = "##/##/####": MascCpo = TblConsFluxo("Data"): Mascara
                        SQL = SQL + " Data =" + MascRetSql
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                    End If
                    Set TblConsFluxo = Nothing
                End If
            End If
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    Me.Caption = "Documentos a Receber em Atraso ..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinFluxoRecAtrRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FinFluxoRecAtrRel AS"
    SQL = SQL + " SELECT * FROM " + TabDocumento + " V"
    SQL = SQL + " WHERE "
    SQL = SQL + " BcoDescData IS NULL"
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = Format(DataInicialReceber, "DD/MM/YYYY"): Mascara
    SQL = SQL + " Vencimento < " + MascRetSql
    SQL = SQL + " AND "
    SQL = SQL + " Pagamento IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa")
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Especie")
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Local")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT  Sum(Valor) AS  Valor FROM " + TabDocumento + " V"
    SQL = SQL + " WHERE "
    SQL = SQL + " BcoDescData IS NULL"
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = Format(DataInicialReceber, "DD/MM/YYYY"): Mascara
    SQL = SQL + " Vencimento < " + MascRetSql
    SQL = SQL + " AND "
    SQL = SQL + " Pagamento IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa")
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Especie")
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Local")
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        SQL = "SELECT Data FROM FinSaldoFluxo"
        SQL = SQL + " WHERE "
        MascTip = "##/##/####": MascCpo = TxtDataBaseMin: Mascara
        SQL = SQL + " Data >=" + MascRetSql
        Set TblConsFluxo = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsFluxo.EOF) Then
            TblConsFluxo.MoveFirst
            '********************************************************************************************************************
            SQL = "UPDATE FinSaldoFluxo SET" + Chr(13)
            If Not (IsNull(TblCons("Valor"))) Then
                MascTip = "99999999#.##": MascCpo = TblCons("Valor") * CDbl(TxtPercentual) / 100: Mascara
            Else
                MascTip = "99999999#.##": MascCpo = "0": Mascara
            End If
            SQL = SQL + "Prazo = Prazo + " + AspTip + MascRet + AspTip + Chr(13)
            SQL = SQL + " WHERE "
            MascTip = "##/##/####": MascCpo = TblConsFluxo("Data"): Mascara
            SQL = SQL + " Data =" + MascRetSql
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        Set TblConsFluxo = Nothing
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Cheques a Receber ..."
    DataBase = CDate(TxtDataBaseMin)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinFluxoCheRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FinFluxoCheRel AS"
    SQL = SQL + " SELECT * FROM " + TabCheque + " V"
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMin: Mascara
    SQL = SQL + " Vencimento BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMax: Mascara
    SQL = SQL + MascRetSql + Chr(13)
    SQL = SQL + " AND "
    SQL = SQL + " Pagamento IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V." + TabChequeEmp)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "V.Especie")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Vencimento, Sum(Valor) AS  Valor FROM " + TabCheque + " V"
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMin: Mascara
    SQL = SQL + " Vencimento BETWEEN " + MascRetSql + " AND "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMax: Mascara
    SQL = SQL + MascRetSql + Chr(13)
    SQL = SQL + " AND "
    SQL = SQL + " Pagamento IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V." + TabChequeEmp)
    SQL = SQL + PLstSel("A", Lista(5), LstTam(5), "R", True, "V.Especie")
    '****************************************************************************************************************************
    SQL = SQL + " GROUP BY Vencimento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            DataConta = TblCons("Vencimento")
            If CDate(DataConta) <= CDate(TxtDataBaseMax) Then
                SQL = "SELECT Data FROM FinSaldoFluxo"
                SQL = SQL + " WHERE "
                MascTip = "##/##/####": MascCpo = Format(DataConta, "DD/MM/YYYY"): Mascara
                SQL = SQL + " Data >=" + MascRetSql
                Set TblConsFluxo = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFluxo.EOF) Then
                    TblConsFluxo.MoveFirst
                    '************************************************************************************************************
                    SQL = "UPDATE FinSaldoFluxo SET" + Chr(13)
                    If Not (IsNull(TblCons("Valor"))) Then
                        MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    Else
                        MascTip = "99999999#.##": MascCpo = "0": Mascara
                    End If
                    SQL = SQL + " Cheque = Cheque + " + AspTip + MascRet + AspTip + Chr(13)
                    SQL = SQL + " WHERE "
                    MascTip = "##/##/####": MascCpo = TblConsFluxo("Data"): Mascara
                    SQL = SQL + " Data =" + MascRetSql
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                End If
                Set TblConsFluxo = Nothing
            End If
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    Me.Caption = "Documentos a Pagar ..."
    DataInicialPagar = DataBase
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FinFluxoCapRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FinFluxoCapRel AS"
    SQL = SQL + " SELECT * FROM CapProcesso P"
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMin: Mascara
    SQL = SQL + " Programacao > " + MascRetSql
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMax: Mascara
    SQL = SQL + " Programacao <= " + MascRetSql
    SQL = SQL + " AND "
    SQL = SQL + " PagamentoData IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Empresa")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT Programacao, Sum(VlrProcesso - VlrDesconto + VlrJuros) AS  Valor FROM CapProcesso P"
    SQL = SQL + " WHERE "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMin: Mascara
    SQL = SQL + " Programacao > " + MascRetSql
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMax: Mascara
    SQL = SQL + " Programacao <= " + MascRetSql
    SQL = SQL + " AND "
    SQL = SQL + " PagamentoData IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Empresa")
    SQL = SQL + " GROUP BY Programacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            DataConta = TblCons("Programacao")
            If CDate(DataConta) < CDate(TxtDataBaseMin) Then DataConta = TxtDataBaseMin
            OkData = True
NovaDataCap:
            Sem = UCase(Left(Format(DataConta, "Long Date"), 3))
            If ChkFinalSemana.Value = False And (Sem = "SÁB" Or Sem = "DOM" Or Sem = "SAT" Or Sem = "SUN") Then OkData = False
            If OkData = True Then
                MascTip = "##/##/####": MascCpo = DataConta: Mascara
                SQL = "SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
                Set TblConsFeriado = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFeriado.EOF) Then OkData = False
                Set TblConsFeriado = Nothing
            End If
            If OkData = False Then
                DataConta = CDate(DataConta) + 1
                OkData = True
                If CDate(DataConta) <= CDate(TxtDataBaseMax) Then GoTo NovaDataCap
            End If
            SQL = "SELECT Data FROM FinSaldoFluxo"
            SQL = SQL + " WHERE "
            MascTip = "##/##/####": MascCpo = Format(DataConta, "DD/MM/YYYY"): Mascara
            SQL = SQL + " Data >=" + MascRetSql
            Set TblConsFluxo = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsFluxo.EOF) Then
                TblConsFluxo.MoveFirst
                '****************************************************************************************************************
                SQL = "UPDATE FinSaldoFluxo SET" + Chr(13)
                If Not (IsNull(TblCons("Valor"))) Then
                    MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                Else
                    MascTip = "99999999#.##": MascCpo = "0": Mascara
                End If
                SQL = SQL + "Pagar = Pagar + " + AspTip + MascRet + AspTip + Chr(13)
                SQL = SQL + " WHERE "
                MascTip = "##/##/####": MascCpo = TblConsFluxo("Data"): Mascara
                SQL = SQL + " Data =" + MascRetSql
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            Set TblConsFluxo = Nothing
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    Me.Caption = "Saldo Final ..."
    SQL = "SELECT * FROM FinSaldoFluxo"
    SQL = SQL + " ORDER BY Data"
    Set TblConsFluxo = AbreTabela.SqlSELECT(SQL)
    TblConsFluxo.MoveFirst
    Saldo = TblConsFluxo("Inicial")
    While Not (TblConsFluxo.EOF)
        '************************************************************************************************************************
        If CDate(TblConsFluxo("Data")) <= CDate(TxtDataBaseMin) Then
            SQL = "UPDATE FinSaldoFluxo SET" + Chr(13)
            SQL = SQL + "Inicial = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "DebApres = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "Vista = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "Prazo = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + " Cheque = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "Pagar = " + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + "Final = " + MSqlNum(0) + " " + Chr(13)
            SQL = SQL + " WHERE "
            MascTip = "##/##/####": MascCpo = TblConsFluxo("Data"): Mascara
            SQL = SQL + " Data =" + MascRetSql
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = "UPDATE FinSaldoFluxo SET" + Chr(13)
            MascTip = "99999999#.##": MascCpo = Saldo: Mascara
            SQL = SQL + "Inicial = " + AspTip + MascRet + AspTip + "," + Chr(13)
            Saldo = Saldo + TblConsFluxo("DebApres")
            Saldo = Saldo - TblConsFluxo("Vista")
            Saldo = Saldo - TblConsFluxo("Prazo")
            Saldo = Saldo - TblConsFluxo("Cheque")
            Saldo = Saldo + TblConsFluxo("Pagar")
            MascTip = "99999999#.##": MascCpo = Saldo: Mascara
            SQL = SQL + "Final = " + AspTip + MascRet + AspTip + Chr(13)
            SQL = SQL + " WHERE "
            MascTip = "##/##/####": MascCpo = TblConsFluxo("Data"): Mascara
            SQL = SQL + " Data =" + MascRetSql
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        TblConsFluxo.MoveNext
    Wend
    Set TblConsFluxo = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Resumo Contas Financeiras..."
    SQL = "DELETE FinSaldoFluxoCF"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT P.Programacao AS Programacao,P.CF AS CF, Sum(P.VlrProcesso - P.VlrDesconto + P.VlrJuros) AS  Valor " + Chr(13)
    SQL = SQL + " FROM CapProcesso P" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TxtDataBaseMin: Mascara
    SQL = SQL + " P.Programacao > " + MascRetSql
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = TxtDataBaseMax: Mascara
    SQL = SQL + " P.Programacao <= " + MascRetSql
    SQL = SQL + " AND "
    SQL = SQL + " P.PagamentoData IS NULL "
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Empresa")
    SQL = SQL + " GROUP BY P.Programacao , P.CF"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            DataConta = TblCons("Programacao")
            If CDate(DataConta) < CDate(TxtDataBaseMin) Then DataConta = TxtDataBaseMin
            OkData = True
NovaDataCapCF:
            Sem = UCase(Left(Format(DataConta, "Long Date"), 3))
            If ChkFinalSemana.Value = False And (Sem = "SÁB" Or Sem = "DOM" Or Sem = "SAT" Or Sem = "SUN") Then OkData = False
            If OkData = True Then
                MascTip = "##/##/####": MascCpo = DataConta: Mascara
                SQL = "SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
                Set TblConsFeriado = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFeriado.EOF) Then OkData = False
                Set TblConsFeriado = Nothing
            End If
            If OkData = False Then
                DataConta = CDate(DataConta) + 1
                OkData = True
                If CDate(DataConta) <= CDate(TxtDataBaseMax) Then GoTo NovaDataCapCF
            End If
            If CDate(DataConta) >= CDate(TblWorkEmp("Data")) And CDate(DataConta) <= CDate(TxtDataBaseMax) Then
                SQL = "SELECT CF FROM FinSaldoFluxoCF"
                SQL = SQL + " WHERE "
                SQL = SQL + " CF = " + AspTip + TblCons("CF") + AspTip
                Set TblConsFluxo = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFluxo.EOF) Then
                    '************************************************************************************************************
                    SQL = "UPDATE FinSaldoFluxoCF SET" + Chr(13)
                    If Not (IsNull(TblCons("Valor"))) Then
                        MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    Else
                        MascTip = "99999999#.##": MascCpo = "0": Mascara
                    End If
                    SQL = SQL + "Valor = Valor + " + AspTip + MascRet + AspTip + Chr(13)
                    SQL = SQL + " WHERE "
                    SQL = SQL + " CF = " + AspTip + TblCons("CF") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    SQL = " INSERT INTO FinSaldoFluxoCF" + Chr(13)
                    SQL = SQL + " (CF,Valor)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + AspTip + TblCons("CF") + AspTip + "," + Chr(13)
                    MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    SQL = SQL + AspTip + MascRet + AspTip + ")"
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsFluxo = Nothing
            End If
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Resumo dos Periodos "
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabela ..."
    SQL = "DELETE FinSaldoFluxoPer"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT TO_CHAR(Vencimento ,'RRRR/MM') AS Vencimento , SUM(Valor) AS Valor"
    SQL = SQL + " FROM " + TabDocumento + " V"
    SQL = SQL + " WHERE Pagamento IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa")
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Especie")
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "V.Local")
    SQL = SQL + " GROUP BY TO_CHAR(Vencimento ,'RRRR/MM')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If Not (IsNull(TblCons("Vencimento"))) And Not (IsNull(TblCons("Valor"))) Then
                SQL = " INSERT INTO FinSaldoFluxoPer" + Chr(13)
                SQL = SQL + " (Empresa,MesAno,Prazo,Cheque,Pagar)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                SQL = SQL + AspTip + TblCons("Vencimento") + AspTip + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                SQL = SQL + MSqlNum(0) + "," + Chr(13)
                SQL = SQL + MSqlNum(0) + ")"
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Resumo de Cheques..."
    '****************************************************************************************************************************
    SQL = "SELECT TO_CHAR(Vencimento ,'RRRR/MM') AS Vencimento , SUM(Valor) AS Valor"
    SQL = SQL + " FROM " + TabCheque + " V"
    SQL = SQL + " WHERE"
    SQL = SQL + " Pagamento IS NULL "
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V." + TabChequeEmp)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "V.Especie")
    SQL = SQL + " GROUP BY TO_CHAR(Vencimento ,'RRRR/MM')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If Not (IsNull(TblCons("Vencimento"))) And Not (IsNull(TblCons("Valor"))) Then
                SQL = " SELECT * FROM FinSaldoFluxoPer" + Chr(13)
                SQL = SQL + " WHERE "
                SQL = SQL + " MesAno = " + AspTip + TblCons("Vencimento") + AspTip
                Set TblConsOk = AbreTabela.SqlSELECT(SQL)
                If TblConsOk.EOF Then
                    SQL = " INSERT INTO FinSaldoFluxoPer" + Chr(13)
                    SQL = SQL + " (Empresa,MesAno,Prazo,Cheque,Pagar)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                    SQL = SQL + AspTip + TblCons("Vencimento") + AspTip + "," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "," + Chr(13)
                    MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                    SQL = SQL + MSqlNum(0) + ")"
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = "UPDATE FinSaldoFluxoPer SET" + Chr(13)
                    MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    SQL = SQL + " Cheque = " + AspTip + MascRet + AspTip + Chr(13)
                    SQL = SQL + " WHERE "
                    SQL = SQL + " MesAno = " + AspTip + TblCons("Vencimento") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Resumo de Pagar..."
    '****************************************************************************************************************************
    SQL = "SELECT TO_CHAR(Programacao ,'RRRR/MM') AS Vencimento , Sum(VlrProcesso - VlrDesconto + VlrJuros) AS  Valor"
    SQL = SQL + " FROM CapProcesso V"
    SQL = SQL + " WHERE "
    SQL = SQL + " PagamentoData IS NULL "
    '****************************************************************************************************************************
    '********************************************* EMPRESA **********************************************************************
    '****************************************************************************************************************************
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa")
    '****************************************************************************************************************************
    SQL = SQL + " GROUP BY TO_CHAR(Programacao ,'RRRR/MM') "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If Not (IsNull(TblCons("Vencimento"))) And Not (IsNull(TblCons("Valor"))) Then
                SQL = " SELECT * FROM FinSaldoFluxoPer" + Chr(13)
                SQL = SQL + " WHERE "
                SQL = SQL + " MesAno = " + AspTip + TblCons("Vencimento") + AspTip
                Set TblConsOk = AbreTabela.SqlSELECT(SQL)
                If TblConsOk.EOF Then
                    SQL = " INSERT INTO FinSaldoFluxoPer" + Chr(13)
                    SQL = SQL + " (Empresa,MesAno,Prazo,Cheque,Pagar)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                    SQL = SQL + AspTip + TblCons("Vencimento") + AspTip + "," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "," + Chr(13)
                    SQL = SQL + MSqlNum(0) + "," + Chr(13)
                    MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    SQL = SQL + AspTip + MascRet + AspTip + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = "UPDATE FinSaldoFluxoPer SET" + Chr(13)
                    MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    SQL = SQL + "Pagar = " + AspTip + MascRet + AspTip + Chr(13)
                    SQL = SQL + " WHERE "
                    SQL = SQL + " MesAno = " + AspTip + TblCons("Vencimento") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Resumo de Tipo de Fornecedores..."
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabela ..."
    SQL = "DELETE FinSaldoFluxoTipo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT P.Programacao AS Programacao,F.Tipo AS Tipo, Sum(P.VlrProcesso - P.VlrDesconto + P.VlrJuros) AS  Valor" + Chr(13)
    SQL = SQL + " FROM CapProcesso P,CadFornecedor F,CadFornecedorTipo T" + Chr(13)
    SQL = SQL + " WHERE P.Fornecedor = F.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Programacao BETWEEN " + MSqlDat(TxtDataBaseMin) + " AND " + MSqlDat(TxtDataBaseMax) + Chr(13)
    SQL = SQL + " AND   P.PagamentoData IS NULL" + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "P.Empresa") + Chr(13)
    SQL = SQL + " GROUP BY P.Programacao,F.Tipo "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            DataConta = TblCons("Programacao")
            If CDate(DataConta) < CDate(TxtDataBaseMin) Then DataConta = TxtDataBaseMin
            OkData = True
NovaDataCapTipo:
            Sem = UCase(Left(Format(DataConta, "Long Date"), 3))
            If ChkFinalSemana.Value = False And (Sem = "SÁB" Or Sem = "DOM" Or Sem = "SAT" Or Sem = "SUN") Then OkData = False
            If OkData = True Then
                MascTip = "##/##/####": MascCpo = DataConta: Mascara
                SQL = "SELECT * FROM CadFeriado WHERE Data = " + MascRetSql
                Set TblConsFeriado = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFeriado.EOF) Then OkData = False
                Set TblConsFeriado = Nothing
            End If
            If OkData = False Then
                DataConta = CDate(DataConta) + 1
                OkData = True
                If CDate(DataConta) <= CDate(TxtDataBaseMax) Then GoTo NovaDataCapTipo
            End If
            If CDate(DataConta) >= CDate(TblWorkEmp("Data")) And CDate(DataConta) <= CDate(TxtDataBaseMax) Then
                SQL = "SELECT Tipo FROM FinSaldoFluxoTipo"
                SQL = SQL + " WHERE "
                SQL = SQL + " Tipo = " + AspTip + TblCons("Tipo") + AspTip
                Set TblConsFluxo = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsFluxo.EOF) Then
                    '************************************************************************************************************
                    SQL = "UPDATE FinSaldoFluxoTipo SET" + Chr(13)
                    If Not (IsNull(TblCons("Valor"))) Then
                        MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    Else
                        MascTip = "99999999#.##": MascCpo = "0": Mascara
                    End If
                    SQL = SQL + "Valor = Valor + " + AspTip + MascRet + AspTip + Chr(13)
                    SQL = SQL + " WHERE "
                    SQL = SQL + " Tipo = " + AspTip + TblCons("Tipo") + AspTip
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    SQL = " INSERT INTO FinSaldoFluxoTipo" + Chr(13)
                    SQL = SQL + " (Tipo,Valor)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + AspTip + TblCons("Tipo") + AspTip + "," + Chr(13)
                    MascTip = "99999999#.##": MascCpo = TblCons("Valor"): Mascara
                    SQL = SQL + AspTip + MascRet + AspTip + ")"
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsFluxo = Nothing
            End If
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Me.Caption = "Gerando o Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    If ChkContabil.Value = 1 Then
        Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoCaixa.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Else
        Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoCaixaGer.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    End If
    Imprimir.WindowTitle = Me.Caption
    DTT = "Date (" + Right(TxtDataBaseMin, 4) + ", " + Mid(TxtDataBaseMin, 4, 2) + ", " + Left(TxtDataBaseMin, 2) + ") "
    Imprimir.SelectionFormula = "{FinSaldoFluxo.Data} > " + DTT
    Imprimir.Action = 1
    '****************************************************************************************************************************
    If ChkFinFluxoCaixaPer.Value = 1 Then
        Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoCaixaPer.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.SelectionFormula = ""
        Imprimir.WindowTitle = Me.Caption
        Imprimir.Action = 1
    End If
    '****************************************************************************************************************************
    If ChkFinFluxoRecRel.Value = 1 Then
        If ArquivExiste(CaminhoRelatorio + "FinFluxoRecRel.rpt") Then
            Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
            Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoRecRel.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            Imprimir.SelectionFormula = ""
            Imprimir.WindowTitle = Me.Caption
            Imprimir.Action = 1
        End If
    End If
    '****************************************************************************************************************************
    If ChkFinFluxoRecAtrRel.Value = 1 Then
        If ArquivExiste(CaminhoRelatorio + "FinFluxoRecAtrRel.rpt") Then
            Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
            Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoRecAtrRel.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            Imprimir.SelectionFormula = ""
            Imprimir.WindowTitle = Me.Caption
            Imprimir.Action = 1
        End If
    End If
    '****************************************************************************************************************************
    If ChkFinFluxoCheRel.Value = 1 Then
        If ArquivExiste(CaminhoRelatorio + "FinFluxoCheRel.rpt") Then
            Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
            Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoCheRel.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            Imprimir.SelectionFormula = ""
            Imprimir.WindowTitle = Me.Caption
            Imprimir.Action = 1
        End If
    End If
    '****************************************************************************************************************************
    If ChkFinFluxoAprRel.Value = 1 Then
        If ArquivExiste(CaminhoRelatorio + "FinFluxoAprRel.rpt") Then
            Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
            Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoAprRel.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            Imprimir.SelectionFormula = ""
            Imprimir.WindowTitle = Me.Caption
            Imprimir.Action = 1
        End If
    End If
    '****************************************************************************************************************************
    If ChkFinFluxoCapRel.Value = 1 Then
        If ArquivExiste(CaminhoRelatorio + "FinFluxoCapRel.rpt") Then
            Imprimir.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
            Imprimir.ReportFileName = CaminhoRelatorio + "FinFluxoCapRel.rpt"
            If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
            Imprimir.SelectionFormula = ""
            Imprimir.WindowTitle = Me.Caption
            Imprimir.Action = 1
        End If
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub


Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub CarregaSaldo()
    If ListaGrupoSelecionado.ListCount = 0 Then ListaGrupo.SetFocus: Exit Sub
    SQL = "SELECT Sum(FinSaldo.Atual) AS Saldo FROM FinSaldo,CadBanco" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " FinSaldo.Banco = CadBanco.Codigo" + Chr(13)
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = TxtDataBaseMin: Mascara: DataIni = MascRetSql
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " FinSaldo.Data = " + DataIni
    '****************************************************************************************************************************
    SQL = SQL + " AND ("
    For A = 0 To ListaGrupoSelecionado.ListCount - 1
        If A <> 0 Then
            SQL = SQL + " OR "
        End If
        SQL = SQL + " CadBanco.Grupo = " + AspTip + Left(ListaGrupoSelecionado.List(A), 2) + AspTip + Chr(13)
    Next A
    SQL = SQL + " ) "
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons("Saldo"))) Then
        MascTip = "999999999#,##": MascCpo = Abs(TblCons("Saldo")): Mascara: TxtSaldoInicial.Text = MascRet
        If TblCons("Saldo") < 0 Then TxtDC = "D" Else TxtDC = "C"
    End If
    Set TblCons = Nothing
End Sub
'*********************************************************************************************************************************
Private Sub TxtDataBaseMin_GotFocus()
    TxtDataBaseMin.SelStart = 0
    TxtDataBaseMin.SelLength = Len(TxtDataBaseMin.Text)
End Sub
Private Sub TxtDataBaseMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataBaseMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0: SendKeys "{TAB}"
        '****************************************************************************************************************************
        LimpaLista (0)
        CarregaLista (1)
        '****************************************************************************************************************************
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataBaseMin_LostFocus()
    If TxtDataBaseMin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataBaseMin.Text: Mascara: TxtDataBaseMin.Text = MascRet
        TxtDataBaseMax = Format(CDate(TxtDataBaseMin) + 30, "DD/MM/YYYY")
    End If
End Sub
Private Sub TxtDataBaseMax_GotFocus()
    TxtDataBaseMax.SelStart = 0
    TxtDataBaseMax.SelLength = Len(TxtDataBaseMax.Text)
End Sub
Private Sub TxtDataBaseMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataBaseMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0: SendKeys "{TAB}"
        '****************************************************************************************************************************
        LimpaLista (0)
        CarregaLista (1)
        '****************************************************************************************************************************
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataBaseMax_LostFocus()
    If TxtDataBaseMax <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataBaseMax.Text: Mascara: TxtDataBaseMax.Text = MascRet
    End If
End Sub
Private Sub TxtSaldoInicial_GotFocus()
    TxtSaldoInicial.SelStart = 0
    TxtSaldoInicial.SelLength = Len(TxtSaldoInicial.Text)
End Sub
Private Sub TxtSaldoInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSaldoInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSaldoInicial_LostFocus()
    If TxtSaldoInicial <> "" Then
        MascTip = "999999999#,##": MascCpo = TxtSaldoInicial.Text: Mascara: TxtSaldoInicial.Text = MascRet
    End If
End Sub
Private Sub TxtDC_GotFocus()
    TxtDC.SelStart = 0
    TxtDC.SelLength = Len(TxtDC.Text)
    TxtDC.BackColor = &H80000016
End Sub
Private Sub TxtDC_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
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
End Sub
Private Sub TxtVista_GotFocus()
    TxtVista.SelStart = 0
    TxtVista.SelLength = Len(TxtVista.Text)
End Sub
Private Sub TxtVista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVista_LostFocus()
    If TxtVista <> "" Then
        MascTip = "999999999#,##": MascCpo = TxtVista.Text: Mascara: TxtVista.Text = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
