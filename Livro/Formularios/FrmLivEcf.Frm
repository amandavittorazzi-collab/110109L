VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivEcf 
   Caption         =   "Cadastro de PDV-Ecfs/Sat/Nfce"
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
   Icon            =   "FrmLivEcf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtTipo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2500
         MaxLength       =   2
         TabIndex        =   4
         ToolTipText     =   "02-Ecf   59-Sat   65-Nfce"
         Top             =   300
         Width           =   420
      End
      Begin VB.TextBox TxtNaoFiscal 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   9420
         MaxLength       =   1
         TabIndex        =   10
         Top             =   300
         Width           =   270
      End
      Begin VB.Frame FraSaldo 
         Height          =   2800
         Left            =   420
         TabIndex        =   15
         Top             =   1500
         Width           =   10300
         Begin VB.HScrollBar ScrollSaldo 
            Height          =   255
            LargeChange     =   1100
            Left            =   2130
            Max             =   6010
            Min             =   60
            SmallChange     =   600
            TabIndex        =   19
            Top             =   2340
            Value           =   100
            Width           =   7995
         End
         Begin VB.Frame FraSaldoBotao 
            Height          =   400
            Left            =   1000
            TabIndex        =   16
            Top             =   2300
            Width           =   950
            Begin Threed.SSCommand CmdSaldo 
               Height          =   300
               Index           =   0
               Left            =   0
               TabIndex        =   17
               ToolTipText     =   "Incluir/Alterar"
               Top             =   0
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   0
               Picture         =   "FrmLivEcf.frx":030A
            End
            Begin Threed.SSCommand CmdSaldo 
               Height          =   300
               Index           =   1
               Left            =   300
               TabIndex        =   18
               ToolTipText     =   "Excluir"
               Top             =   0
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   529
               _StockProps     =   78
               BevelWidth      =   0
               Picture         =   "FrmLivEcf.frx":0624
            End
         End
         Begin VB.Frame FraSaldoBase 
            Caption         =   "FraSaldoBase"
            Height          =   2100
            Left            =   500
            TabIndex        =   20
            Top             =   120
            Width           =   9600
            Begin VB.Frame FraSaldoNavega 
               Caption         =   "FraSaldoNavega"
               Height          =   1250
               Left            =   150
               TabIndex        =   21
               Top             =   150
               Width           =   13300
               Begin MSDataGridLib.DataGrid DBGridSaldo 
                  Bindings        =   "FrmLivEcf.frx":077E
                  Height          =   1420
                  Left            =   100
                  TabIndex        =   22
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
                  ColumnCount     =   2
                  BeginProperty Column00 
                     DataField       =   "Data"
                     Caption         =   "Data"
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
                     DataField       =   "Saldo"
                     Caption         =   "Saldo Inicial do Dia"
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
                        Alignment       =   1
                        ColumnAllowSizing=   0   'False
                        ColumnWidth     =   1604,976
                     EndProperty
                  EndProperty
               End
            End
            Begin VB.Frame FraSaldoDados 
               Caption         =   "                                                                                           FraSaldoDados"
               Height          =   500
               Left            =   200
               TabIndex        =   23
               Top             =   1500
               Width           =   13300
               Begin VB.TextBox TxtGridSaldo 
                  BackColor       =   &H80000018&
                  Height          =   285
                  Index           =   1
                  Left            =   645
                  TabIndex        =   25
                  Top             =   0
                  Width           =   280
               End
               Begin VB.TextBox TxtGridSaldo 
                  BackColor       =   &H80000018&
                  Height          =   285
                  Index           =   0
                  Left            =   360
                  TabIndex        =   24
                  Top             =   0
                  Width           =   280
               End
            End
         End
         Begin VB.CommandButton CmdSaldoFirst 
            Height          =   300
            Left            =   100
            Picture         =   "FrmLivEcf.frx":0796
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   500
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoPrevious 
            Height          =   300
            Left            =   100
            Picture         =   "FrmLivEcf.frx":1060
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   800
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoNext 
            Height          =   300
            Left            =   100
            Picture         =   "FrmLivEcf.frx":192A
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   1100
            UseMaskColor    =   -1  'True
            Width           =   300
         End
         Begin VB.CommandButton CmdSaldoLast 
            Height          =   300
            Left            =   100
            Picture         =   "FrmLivEcf.frx":21F4
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   1400
            UseMaskColor    =   -1  'True
            Width           =   300
         End
      End
      Begin VB.TextBox TxtEcf 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1300
         MaxLength       =   3
         TabIndex        =   2
         Top             =   300
         Width           =   550
      End
      Begin VB.TextBox TxtSerial 
         Height          =   315
         Left            =   6000
         MaxLength       =   20
         TabIndex        =   8
         Top             =   300
         Width           =   2400
      End
      Begin VB.TextBox TxtFabricante 
         Height          =   315
         Left            =   1300
         MaxLength       =   30
         TabIndex        =   12
         Top             =   700
         Width           =   3700
      End
      Begin VB.TextBox TxtAquisicao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4005
         MaxLength       =   10
         TabIndex        =   6
         Top             =   300
         Width           =   1000
      End
      Begin VB.TextBox TxtModelo 
         Height          =   315
         Left            =   6000
         MaxLength       =   30
         TabIndex        =   14
         Top             =   700
         Width           =   3690
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   30
         Top             =   5040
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
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEcf.frx":2ABE
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   32
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEcf.frx":3210
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   33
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
         TabIndex        =   34
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEcf.frx":3962
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   35
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEcf.frx":40B4
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   36
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivEcf.frx":4806
      End
      Begin VB.OptionButton OptEcf 
         Caption         =   "Ecf"
         Height          =   195
         Left            =   5535
         TabIndex        =   37
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptSerial 
         Caption         =   "Serial"
         Height          =   195
         Left            =   7360
         TabIndex        =   38
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10740
         Top             =   5460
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
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   30
         Top             =   5340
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
               Picture         =   "FrmLivEcf.frx":4DA0
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":50BC
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":53D8
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":56F4
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":5FD0
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":62EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":6740
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":6B94
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEcf.frx":6EB0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblTipo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo :"
         Height          =   210
         Left            =   2100
         TabIndex        =   3
         Top             =   300
         Width           =   390
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         Caption         =   "Não Fiscal :"
         Height          =   210
         Left            =   8520
         TabIndex        =   9
         Top             =   300
         Width           =   840
      End
      Begin VB.Label LblEcf 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   180
         TabIndex        =   1
         Top             =   300
         Width           =   585
      End
      Begin VB.Label LblSerial 
         AutoSize        =   -1  'True
         Caption         =   "&Serial :"
         Height          =   195
         Left            =   5200
         TabIndex        =   7
         Top             =   300
         Width           =   480
      End
      Begin VB.Label LblFabricante 
         AutoSize        =   -1  'True
         Caption         =   "&Fabricante :"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   700
         Width           =   840
      End
      Begin VB.Label LblAquisicao 
         AutoSize        =   -1  'True
         Caption         =   "&Aquisição:"
         Height          =   210
         Left            =   3105
         TabIndex        =   5
         Top             =   300
         Width           =   765
      End
      Begin VB.Label LblModelo 
         AutoSize        =   -1  'True
         Caption         =   "&Modelo :"
         Height          =   195
         Left            =   5200
         TabIndex        =   13
         Top             =   700
         Width           =   615
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   39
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
Attribute VB_Name = "FrmLivEcf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblLivEcf As Recordset
Dim TblLivEcfAux As Recordset
Dim Ecf As String
'******************* Saldo *********************************
Dim TabelaCriada As String
Dim WithEvents TblGridLivEcfSaldo As Recordset
Attribute TblGridLivEcfSaldo.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    On Error Resume Next
    '******************* Saldo *****************************
    TabelaTmp = "LivEcfSaldoTmp"
    IndiceTmp = "Ecf"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '******************* Saldo *****************************
    Set TblGridLivEcfSaldo = New Recordset
    '*******************************************************
    TabNavegacao.Tab = 0
    '*******************************************************
    On Error GoTo 0
    PosicionarGrid
    Me.Show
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
    '***************************************************************************
    '                    HELP
    '***************************************************************************
    Arq = "F:\Integrado\" + CaminhoOracle + "\Help\" + Mid(Me.Name, 4) + ".Pdf"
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
    '***************************************************************************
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
    OptEcf.Visible = False
    OptSerial.Visible = False
    OptEcf.Value = False
    OptSerial.Value = False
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
End Sub
Private Sub Ativa_Campos()
    TxtEcf.Enabled = True
    TxtSerial.Enabled = True
    TxtTipo.Enabled = True
    TxtNaoFiscal.Enabled = True
    TxtFabricante.Enabled = True
    TxtAquisicao.Enabled = True
    TxtModelo.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEcf.Enabled = False
    TxtSerial.Enabled = False
    TxtTipo.Enabled = False
    TxtNaoFiscal.Enabled = False
    TxtFabricante.Enabled = False
    TxtAquisicao.Enabled = False
    TxtModelo.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM LivEcf WHERE Ecf = " + MSqlStr(TblLivEcf("Ecf")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivEcfAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivEcfAux("Ecf"))) Then TxtEcf = Trim(TblLivEcfAux("Ecf")) Else TxtEcf = ""
    If Not (IsNull(TblLivEcfAux("Serial"))) Then TxtSerial = Trim(TblLivEcfAux("Serial")) Else TxtSerial = ""
    If Not (IsNull(TblLivEcfAux("Tipo"))) Then TxtTipo = Trim(TblLivEcfAux("Tipo")) Else TxtTipo = ""
    If Not (IsNull(TblLivEcfAux("NaoFiscal"))) Then TxtNaoFiscal = Trim(TblLivEcfAux("NaoFiscal")) Else TxtNaoFiscal = ""
    If Not (IsNull(TblLivEcfAux("Fabricante"))) Then TxtFabricante = Trim(TblLivEcfAux("Fabricante")) Else TxtFabricante = ""
    If Not (IsNull(TblLivEcfAux("Aquisicao"))) Then TxtAquisicao = Trim(TblLivEcfAux("Aquisicao")) Else TxtAquisicao = ""
    If Not (IsNull(TblLivEcfAux("Modelo"))) Then TxtModelo = Trim(TblLivEcfAux("Modelo")) Else TxtModelo = ""
    Ecf = TxtEcf
    '*******************************************************
    '*******************************************************
    '*******************************************************
    On Error GoTo 0
    TabelaCriada = ""
    CriarTabelaTmp
    DisplaySaldo
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtEcf Then Exit Sub
    TabelaCriada = TxtEcf
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivEcfSaldoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivEcfSaldoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivEcfSaldo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Ecf = " + MSqlStr(TxtEcf) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = TxtEcf: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serial": CpoTxt(NCpo) = TxtSerial: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "NaoFiscal": CpoTxt(NCpo) = TxtNaoFiscal: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fabricante": CpoTxt(NCpo) = TxtFabricante: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Aquisicao": CpoTxt(NCpo) = TxtAquisicao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Modelo": CpoTxt(NCpo) = TxtModelo: CpoMas(NCpo) = "A30"
    '******************* Saldo *********************************
    SQL = "DELETE LivEcfSaldo WHERE Ecf = " + MSqlStr(TxtEcf) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '*******************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivEcf WHERE Ecf = " + MSqlStr(TxtEcf) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '*********************** MULTIUSUARIO ***************************
        SQL = "SELECT Max(Ecf) FROM LivEcf" + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxEcf = 0
        If Not (TblCons.EOF) Then MaxEcf = TblCons(0)
        Set TblCons = Nothing
        '***********************************************************
        Mult = False
10
        SQL = "SELECT * FROM LivEcf WHERE Ecf = " + MSqlStr(TxtEcf) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtEcf) < Val(MaxEcf) Then TxtEcf = MaxEcf
            TxtEcf = CStr(Val(TxtEcf) + 1)
            MascTip = "###": MascCpo = TxtEcf: Mascara: TxtEcf = MascRet
            CpoTxt(1) = TxtEcf
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO LivEcf(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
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
        '******************* Saldo *********************************
        SQL = "UPDATE LivEcfSaldoTmp SET Ecf = " + MSqlStr(TxtEcf) + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        SQL = "INSERT INTO LivEcfSaldo "
        SQL = SQL + " SELECT * FROM LivEcfSaldoTmp WHERE Ecf = " + MSqlStr(TxtEcf)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivEcf SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Ecf = " + MSqlStr(Ecf) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '******************* Saldo *********************************
        SQL = "INSERT INTO LivEcfSaldo "
        SQL = SQL + " SELECT * FROM LivEcfSaldoTmp WHERE Ecf = " + MSqlStr(TxtEcf)
        AbreTabela.SqlSELECT (SQL)
        '*******************************************************
        Screen.MousePointer = 0
    End If
    Exit Sub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção!"
        Screen.MousePointer = 0
        Exit Sub
    End If
    On Error GoTo 0
    Exit Sub
End Sub
Private Sub Limpa_Campos()
    TxtEcf = ""
    TxtSerial = ""
    TxtTipo = ""
    TxtNaoFiscal = ""
    TxtFabricante = ""
    TxtAquisicao = ""
    TxtModelo = ""
    FocoPoint = False
    TxtEcf.BackColor = &H80000005
    '******************* Saldo *********************************
    For A = 0 To 1
        TxtGridSaldo(A) = ""
    Next A
    '*******************************************************
    On Error Resume Next
    SQL = "DELETE LivEcfSaldoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '*******************************************************
    On Error Resume Next
    TblGridLivEcfSaldo.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivEcfSaldo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridSaldo.DataSource = TblGridLivEcfSaldo
    '*******************************************************
End Sub
Private Sub Botao_Gravar()
    If TxtEcf = "" Then TxtEcf.SetFocus: Exit Sub
    If TxtSerial = "" Then TxtSerial.SetFocus: Exit Sub
    '    If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtFabricante = "" Then TxtFabricante.SetFocus: Exit Sub
    If TxtAquisicao = "" Then TxtAquisicao.SetFocus: Exit Sub
    If TxtModelo = "" Then TxtModelo.SetFocus: Exit Sub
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
        Ativa_Campos
        Limpa_Campos
        TxtEcf.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtEcf.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtEcf.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtEcf.SetFocus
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
        OptEcf.Visible = True
        OptSerial.Visible = True
        Navega.Visible = True
        OptEcf.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivEcf.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivEcf"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivEcf.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Ecf <> TxtEcf Then
            SQL = "SELECT Ecf FROM LivEcf Where Ecf = " + MSqlStr(TxtEcf)
            Set TblLivEcf = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivEcf.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção"
                TxtEcf.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    OptEcf_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '*******************************************************-
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '*******************************************************-
10
    Gravar.Enabled = False
    TxtEcf.SetFocus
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
    TblLivEcf.MoveFirst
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
    If TblLivEcf.BOF Then Exit Sub
    TblLivEcf.MovePrevious
    If TblLivEcf.BOF Then Exit Sub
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
    If TblLivEcf.EOF Then Exit Sub
    TblLivEcf.MoveNext
    If TblLivEcf.EOF Then Exit Sub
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
    TblLivEcf.MoveLast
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
    Navega.SelStart = TblLivEcf.AbsolutePosition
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
    TblLivEcf.MoveFirst
    TblLivEcf.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEcf_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivEcf" + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '*******************************************************
    SQL = "SELECT Ecf FROM LivEcf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Ecf"
    Set TblLivEcf = AbreTabela.SqlSELECT(SQL)
    TblLivEcf.MoveFirst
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
Private Sub OptSerial_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivEcf" + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '*******************************************************
    SQL = "SELECT Ecf FROM LivEcf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + "ORDER BY Serial"
    Set TblLivEcf = AbreTabela.SqlSELECT(SQL)
    TblLivEcf.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptSerial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtEcf_GotFocus()
    If Opcao = "I" Then
        SQL = "SELECT Max(LivEcf.Ecf) AS Ecf FROM LivEcf" + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblLivEcf = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblLivEcf("Ecf")) Then
            TxtEcf = "1"
        Else
            TxtEcf = CStr(Val(TblLivEcf("Ecf")) + 1)
        End If
        MascTip = "###": MascCpo = TxtEcf: Mascara: TxtEcf = MascRet
    End If
    MensStatusBar "[F1]-Grid"
    TxtEcf.SelStart = 0
    TxtEcf.SelLength = Len(TxtEcf)
    TxtEcf.BackColor = &H80000016
End Sub
Private Sub TxtEcf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEcf = ""
        FocoPoint = True
        Set Foco = Me.TxtEcf
        FrmGridLivEcf.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEcf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEcf_LostFocus()
    TxtEcf.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtEcf = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtEcf = "" Then Exit Sub
    MascTip = "###": MascCpo = TxtEcf: Mascara: TxtEcf = MascRet
    CriarTabelaTmp
    SQL = "SELECT Ecf FROM LivEcf Where Ecf = " + MSqlStr(TxtEcf) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivEcf.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção"
            Limpa_Campos
            TxtEcf.SetFocus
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
            MsgBox "Não Cadastrado", vbExclamation, "Atenção"
            TxtEcf.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtSerial_GotFocus()
    TxtSerial.SelStart = 0
    TxtSerial.SelLength = Len(TxtSerial)
    TxtSerial.BackColor = &H80000016
End Sub
Private Sub TxtSerial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSerial_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSerial_LostFocus()
    TxtSerial.BackColor = &H80000005
End Sub
Private Sub TxtTipo_GotFocus()
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    If TxtTipo = "" Then Exit Sub
    If TxtTipo = "02" Then Exit Sub
    If TxtTipo = "59" Then Exit Sub
    If TxtTipo = "65" Then Exit Sub
    MsgBox "Tipos possíveis - 02/59/65", vbExclamation, "Atenção"
    TxtTipo.SetFocus
End Sub
Private Sub TxtNaoFiscal_GotFocus()
    TxtNaoFiscal.SelStart = 0
    TxtNaoFiscal.SelLength = Len(TxtNaoFiscal)
    TxtNaoFiscal.BackColor = &H80000016
End Sub
Private Sub TxtNaoFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNaoFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtNaoFiscal_DblClick: KeyAscii = 0
End Sub
Private Sub TxtNaoFiscal_LostFocus()
    TxtNaoFiscal.BackColor = &H80000005
End Sub
Private Sub TxtNaoFiscal_DblClick()
    If Trim(TxtNaoFiscal) = "" Then TxtNaoFiscal = "X": Sendkeys "{TAB}": Exit Sub
    If TxtNaoFiscal = "X" Then TxtNaoFiscal = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFabricante_GotFocus()
    TxtFabricante.SelStart = 0
    TxtFabricante.SelLength = Len(TxtFabricante)
    TxtFabricante.BackColor = &H80000016
End Sub
Private Sub TxtFabricante_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFabricante_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFabricante_LostFocus()
    TxtFabricante.BackColor = &H80000005
End Sub
Private Sub TxtAquisicao_GotFocus()
    If Opcao = "I" And (TxtAquisicao = "" Or Val(TxtAquisicao) = 0) Then
        TxtAquisicao = CStr(TblWorkEmp("Data"))
    End If
    TxtAquisicao.SelStart = 0
    TxtAquisicao.SelLength = Len(TxtAquisicao)
    TxtAquisicao.BackColor = &H80000016
End Sub
Private Sub TxtAquisicao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAquisicao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAquisicao_LostFocus()
    TxtAquisicao.BackColor = &H80000005
    If Len(TxtAquisicao) <> 0 Then
        Set Foco = Me.TxtAquisicao
        MascTip = "##/##/####": MascCpo = TxtAquisicao: Mascara: TxtAquisicao = MascRet
    End If
End Sub
Private Sub TxtModelo_GotFocus()
    TxtModelo.SelStart = 0
    TxtModelo.SelLength = Len(TxtModelo)
    TxtModelo.BackColor = &H80000016
End Sub
Private Sub TxtModelo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtModelo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdSaldo(0).SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtModelo_LostFocus()
    TxtModelo.BackColor = &H80000005
End Sub
Private Sub PosicionarGrid()
    '******************* Saldo *********************************
    PosL = 400
    ScrollSaldo.Min = 0
    ScrollSaldo.Value = 0
    ScrollSaldo.Max = 0
    For A = 0 To 1
        TxtGridSaldo(A).Alignment = DBGridSaldo.Columns(A).Alignment
        TxtGridSaldo(A).Top = 0
        TxtGridSaldo(A).Left = PosL
        TxtGridSaldo(A).Width = DBGridSaldo.Columns(A).Width
        ScrollSaldo.Max = ScrollSaldo.Max + DBGridSaldo.Columns(A).Width
        PosL = PosL + DBGridSaldo.Columns(A).Width
    Next A
    '*******************************************************
    FraSaldo.Caption = ""
    FraSaldoBase.Caption = ""
    FraSaldoNavega.Caption = ""
    FraSaldoDados.Caption = ""
    FraSaldoBase.BorderStyle = 0
    FraSaldoNavega.BorderStyle = 0
    FraSaldoDados.BorderStyle = 0
    FraSaldoBotao.BorderStyle = 0
    '*******************************************************
    DBGridSaldo.Left = 100
    DBGridSaldo.Top = 50
    DBGridSaldo.Height = 1420
    DBGridSaldo.Width = PosL
    '*******************************************************
    FraSaldoBase.Left = 500
    FraSaldoBase.Top = 120
    FraSaldoBase.Height = 2100
    FraSaldoBase.Width = PosL + 100
    '*******************************************************
    FraSaldoNavega.Left = 0
    FraSaldoNavega.Top = 0
    FraSaldoNavega.Height = 1500
    FraSaldoNavega.Width = PosL + 200
    '*******************************************************
    FraSaldoDados.Left = 0
    FraSaldoDados.Top = 1500
    FraSaldoDados.Height = 500
    FraSaldoDados.Width = PosL + 200
    '*******************************************************
    FraSaldoBotao.Left = 1000
    FraSaldoBotao.Top = 2300
    FraSaldoBotao.Height = 400
    FraSaldoBotao.Width = 950
    '*******************************************************
    CmdSaldoFirst.Left = 100
    CmdSaldoFirst.Top = 500
    CmdSaldoFirst.Height = 300
    CmdSaldoFirst.Width = 300
    '*******************************************************
    CmdSaldoPrevious.Left = 100
    CmdSaldoPrevious.Top = 800
    CmdSaldoPrevious.Height = 300
    CmdSaldoPrevious.Width = 300
    '*******************************************************
    CmdSaldoNext.Left = 100
    CmdSaldoNext.Top = 1100
    CmdSaldoNext.Height = 300
    CmdSaldoNext.Width = 300
    '*******************************************************
    CmdSaldoLast.Left = 100
    CmdSaldoLast.Top = 1400
    CmdSaldoLast.Height = 300
    CmdSaldoLast.Width = 300
    '*******************************************************
    '*******************************************************
    '*******************************************************
End Sub
Private Sub ScrollSaldo_Change()
    '******************* Saldo *********************************
    FraSaldoNavega.Left = -ScrollSaldo.Value
    FraSaldoDados.Left = -ScrollSaldo.Value
End Sub
'*******************************************************
'******************* Saldo *********************************
'*******************************************************
Private Sub CmdSaldo_GotFocus(Index As Integer)
    ScrollSaldo.Value = 0
    FraSaldoNavega.Left = 0
End Sub
Private Sub CmdSaldo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdSaldo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdSaldo(Index).SetFocus
End Sub
Private Sub CmdSaldo_Click(Index As Integer)
    If TxtGridSaldo(0) = "" Then
        TxtGridSaldo(0).SetFocus
        Exit Sub
    End If
    '---------------- GRAVAR -----------------
    SQL = "DELETE LivEcfSaldoTmp" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    MascMsg = "": MascTip = "##/##/####": MascCpo = TxtGridSaldo(0): Mascara
    SQL = SQL + " Data = " + MascRetSql
    SQL = SQL + " AND ECF = " + MSqlStr(TxtEcf)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivEcfSaldoTmp (" + Chr(13)
        SQL = SQL + " Ecf" + ", " + Chr(13)
        SQL = SQL + " Empresa" + ", " + Chr(13)
        SQL = SQL + " Data" + ", " + Chr(13)
        SQL = SQL + " Saldo" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtEcf) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        MascMsg = "": MascTip = "##/##/####": MascCpo = TxtGridSaldo(0): Mascara
        SQL = SQL + MascRetSql + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridSaldo(1)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '*******************************************************
    DisplaySaldo
    '*******************************************************
    For A = 0 To 1
        TxtGridSaldo(A) = ""
    Next A
    TxtGridSaldo(0).SetFocus
End Sub
Private Sub DisplaySaldo()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivEcfSaldoTmp.Data As " + DBGridSaldo.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivEcfSaldoTmp.Saldo As " + DBGridSaldo.Columns(1).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivEcfSaldoTmp"
    SQL = SQL + " ORDER BY LivEcfSaldoTmp.Data"
    '*******************************************************
    On Error Resume Next
    TblGridLivEcfSaldo.Close
    On Error GoTo 0
    TblGridLivEcfSaldo.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridSaldo.DataSource = TblGridLivEcfSaldo
    If Not (TblGridLivEcfSaldo.EOF) Then TblGridLivEcfSaldo.MoveLast
End Sub
Private Sub CmdSaldoFirst_Click()
    If Not (TblGridLivEcfSaldo.EOF) Then TblGridLivEcfSaldo.MoveFirst
    CmdSaldoFirst.SetFocus
End Sub
Private Sub CmdSaldoPrevious_Click()
    If Not TblGridLivEcfSaldo.BOF Then TblGridLivEcfSaldo.MovePrevious
    If DBGridSaldo.Row < 0 Then TblGridLivEcfSaldo.MoveFirst
    CmdSaldoPrevious.SetFocus
End Sub
Private Sub CmdSaldoNext_Click()
    If Not TblGridLivEcfSaldo.EOF Then TblGridLivEcfSaldo.MoveNext
    If DBGridSaldo.Row < 0 Then TblGridLivEcfSaldo.MoveLast
    CmdSaldoNext.SetFocus
End Sub
Private Sub CmdSaldoLast_Click()
    If Not (TblGridLivEcfSaldo.EOF) Then TblGridLivEcfSaldo.MoveLast
    CmdSaldoLast.SetFocus
End Sub
Private Sub DBGridSaldo_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 1
        TxtGridSaldo(A) = DBGridSaldo.Columns(A)
    Next A
End Sub
Private Sub TxtGridSaldo_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '*******************************************************
    TxtGridSaldo(Index).SelStart = 0
    TxtGridSaldo(Index).SelLength = Len(TxtGridSaldo(Index))
    TxtGridSaldo(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridSaldo(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollSaldo.Value = ScrollPosicao
    FraSaldoNavega.Left = -ScrollSaldo.Value
End Sub
Private Sub TxtGridSaldo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridSaldo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 1 Then
            If TxtGridSaldo(1) = "" Then TxtGridSaldo(1).SetFocus: Exit Sub
            CmdSaldo(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
        If KeyAscii = Asc(",") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridSaldo_LostFocus(Index As Integer)
    Dim Masc(1) As String
    Masc(0) = "##/##/####"              'Data
    Masc(1) = "999999999999#,##"        'Saldo
    TxtGridSaldo(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridSaldo(0) = "" And FocoPoint = False Then
        For A = 0 To 1
            TxtGridSaldo(A) = ""
        Next A
        Botao_Gravar
        Exit Sub
    End If
    If Len(TxtGridSaldo(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridSaldo(Index): Mascara: TxtGridSaldo(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivEcfSaldoTmp.Data As " + DBGridSaldo.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivEcfSaldoTmp.Saldo As " + DBGridSaldo.Columns(1).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivEcfSaldoTmp"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " LivEcfSaldoTmp.Data = " + MSqlStr(TxtGridSaldo(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 1
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridSaldo(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridSaldo(A): Mascara: TxtGridSaldo(A) = MascRet
                        End If
                    Else
                        TxtGridSaldo(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '*********************************************************
End Sub
