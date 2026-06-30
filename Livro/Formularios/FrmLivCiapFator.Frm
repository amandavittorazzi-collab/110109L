VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivCiapFator 
   Caption         =   "Cadastro de Tabelas de Fatores do CIAP"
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
   Icon            =   "FrmLivCiapFator.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   90
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.Frame FraMesAnoPrincipal 
         Caption         =   "FraMesAnoPrincipal"
         Height          =   3105
         Left            =   390
         TabIndex        =   6
         Top             =   1140
         Width           =   10500
         Begin VB.Frame FraMesAno 
            Caption         =   "FraMesAno"
            Height          =   2800
            Left            =   100
            TabIndex        =   7
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollMesAno 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               SmallChange     =   600
               TabIndex        =   12
               Top             =   2340
               Width           =   7400
            End
            Begin VB.Frame FraMesAnoBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   8
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdMesAno 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   9
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivCiapFator.frx":08CA
               End
               Begin Threed.SSCommand CmdMesAno 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   10
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivCiapFator.frx":0BE4
               End
               Begin Threed.SSCommand CmdMesAno 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   11
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivCiapFator.frx":0D3E
               End
            End
            Begin VB.Frame FraMesAnoBase 
               Caption         =   "FraMesAnoBase"
               Height          =   2100
               Left            =   680
               TabIndex        =   13
               Top             =   120
               Width           =   9500
               Begin VB.Frame FraMesAnoNavega 
                  Caption         =   "FraMesAnoNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   14
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridMesAno 
                     Bindings        =   "FrmLivCiapFator.frx":12D8
                     Height          =   1425
                     Left            =   60
                     TabIndex        =   15
                     Top             =   210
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
                     ColumnCount     =   4
                     BeginProperty Column00 
                        DataField       =   "Mesano"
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
                        DataField       =   "Vrsaidas"
                        Caption         =   "Saídas Tributadas"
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
                     BeginProperty Column02 
                        DataField       =   "Vrsaidasescriturada"
                        Caption         =   "Saidas e Serviços Escritur."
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
                        DataField       =   "Fator"
                        Caption         =   "Fator"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,00000000"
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
                           ColumnWidth     =   794,835
                        EndProperty
                        BeginProperty Column01 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1995,024
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1995,024
                        EndProperty
                        BeginProperty Column03 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1500,095
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraMesAnoDados 
                  Caption         =   "                                                                                           FraMesAnoDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   16
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridMesAno 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   3
                     Left            =   1215
                     TabIndex        =   20
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMesAno 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     TabIndex        =   19
                     ToolTipText     =   "Total Saidas e Serviços Escriturados"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMesAno 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     TabIndex        =   18
                     ToolTipText     =   "Valor Saidas e Serviços Isentas e Não Tributados"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMesAno 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   17
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdMesAnoFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivCiapFator.frx":12F0
               Style           =   1  'Graphical
               TabIndex        =   21
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdMesAnoPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivCiapFator.frx":1BBA
               Style           =   1  'Graphical
               TabIndex        =   22
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdMesAnoNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivCiapFator.frx":2484
               Style           =   1  'Graphical
               TabIndex        =   23
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdMesAnoLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivCiapFator.frx":2D4E
               Style           =   1  'Graphical
               TabIndex        =   24
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdMesAnoScroll 
               Height          =   1335
               Left            =   450
               TabIndex        =   25
               Top             =   420
               Width           =   285
               _ExtentX        =   503
               _ExtentY        =   2355
               _Version        =   393216
               OLEDropMode     =   1
               Orientation     =   1
               TickStyle       =   3
            End
         End
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   870
         MaxLength       =   2
         TabIndex        =   2
         Top             =   400
         Width           =   420
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5970
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   4
         Top             =   400
         Width           =   420
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   26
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
         TabIndex        =   27
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapFator.frx":3618
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   28
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapFator.frx":3D6A
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   29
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
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapFator.frx":44BC
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCiapFator.frx":4C0E
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   32
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivCiapFator.frx":5360
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   33
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   195
         Left            =   7360
         TabIndex        =   34
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10860
         Top             =   5460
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
         Left            =   0
         Top             =   5310
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   10
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":58FA
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":5C16
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":5F32
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":624E
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":6B2A
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":6E46
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":729A
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":76EE
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":7A0A
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCiapFator.frx":7D24
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   36
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivCiapFator.frx":803E
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "<<<< APENAS 24 ou 48 PARCELAS"
         ForeColor       =   &H000000FF&
         Height          =   210
         Index           =   1
         Left            =   1380
         TabIndex        =   38
         Top             =   450
         Width           =   2580
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Index           =   0
         Left            =   180
         TabIndex        =   1
         Top             =   450
         Width           =   585
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   5220
         TabIndex        =   3
         Top             =   450
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   6390
         TabIndex        =   5
         Top             =   405
         Width           =   4500
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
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
         Height          =   225
         Left            =   150
         TabIndex        =   37
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   35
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
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Object.Visible         =   0   'False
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
            Object.Visible         =   0   'False
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importar Valores da Apuração"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivCiapFator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*********************************************************************************************************************************
Dim A As Integer
Dim Opcao As String
Dim TblLivCiapFator As Recordset
Dim TblLivCiapFatorAux As Recordset
Dim Codigo As String
Dim TabelaCriada As String
'*********************************************************************************************************************************
'************************************************** MESANO ***********************************************************************
'*********************************************************************************************************************************
Dim ColunaMesAnoSel As String
Dim WithEvents TblGridLivCiapFatorItem As Recordset
Attribute TblGridLivCiapFatorItem.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    '********************************************* MESANO ***********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivCiapFatorItemTmp"
    IndiceTmp = "Codigo,MesAno"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* MESANO ***********************************************************************
    '****************************************************************************************************************************
    Set TblGridLivCiapFatorItem = New Recordset
    '****************************************************************************************************************************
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
    '****************************************************************************************************************************
    'HELP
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
    TlbOpcoes.Buttons(11).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptCodigo.Visible = False
    OptEmpresa.Visible = False
    OptCodigo.Value = False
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
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtEmpresa.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEmpresa.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivCiapFator.EOF Or TblLivCiapFator.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivCiapFator WHERE Codigo = " + MSqlStr(TblLivCiapFator("Codigo")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivCiapFatorAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivCiapFatorAux("Codigo"))) Then TxtCodigo = Trim(TblLivCiapFatorAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblLivCiapFatorAux("Empresa"))) Then TxtEmpresa = Trim(TblLivCiapFatorAux("Empresa")) Else TxtEmpresa = ""
    DescricaoEmpresa
    Codigo = TxtCodigo
    DispLblNavegacao
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayMesAno
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '****************************************************************************************************************************
    '********************************************* MESANO ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCiapFatorItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivCiapFatorItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCiapFatorItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + "....."
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    CmdMesAno_Click (0)
    Botao_Gravar
    If Opcao = "I" Or Opcao = "A" Then
        Gravar_Tabela
    End If
    If Opcao = "I" Then
        Opcao = "A"
        Gravar.Caption = "&Alterar"
    End If
    Screen.MousePointer = 0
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    '****************************************************************************************************************************
    '********************************************* MESANO ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCiapFatorItem WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivCiapFator WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivCiapFator(" + Chr(13)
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
        '************************************************************************************************************************
        '***************************************** MESANO ***********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivCiapFatorItem "
        SQL = SQL + " SELECT * FROM LivCiapFatorItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivCiapFator SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** MESANO ***********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivCiapFatorItem "
        SQL = SQL + " SELECT * FROM LivCiapFatorItemTmp WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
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
    TxtCodigo = ""
    TxtEmpresa = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* MESANO ***********************************************************************
    '****************************************************************************************************************************
    ScrollMesAno = 0
    For A = 0 To 3
        TxtGridMesAno(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivCiapFatorItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapFatorItem.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivCiapFatorItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMesAno.DataSource = TblGridLivCiapFatorItem
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* MESANO ***********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollMesAno.Min = 0
    ScrollMesAno.Value = 0
    ScrollMesAno.Max = 0
    For A = 0 To 3
        TxtGridMesAno(A).Alignment = DBGridMesAno.Columns(A).Alignment
        TxtGridMesAno(A).Top = 0
        TxtGridMesAno(A).Left = PosL
        TxtGridMesAno(A).Width = DBGridMesAno.Columns(A).Width
        ScrollMesAno.Max = ScrollMesAno.Max + DBGridMesAno.Columns(A).Width
        PosL = PosL + DBGridMesAno.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraMesAnoPrincipal.Caption = ""
    FraMesAno.Caption = ""
    FraMesAnoBase.Caption = ""
    FraMesAnoNavega.Caption = ""
    FraMesAnoDados.Caption = ""
    FraMesAnoBase.BorderStyle = 0
    FraMesAnoNavega.BorderStyle = 0
    FraMesAnoDados.BorderStyle = 0
    FraMesAnoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridMesAno.Left = 100
    DBGridMesAno.Top = 50
    DBGridMesAno.Height = 1420
    DBGridMesAno.Width = PosL
    '****************************************************************************************************************************
    FraMesAno.Left = 100
    FraMesAno.Top = 150
    FraMesAno.Height = 2800
    FraMesAno.Width = 10300
    '****************************************************************************************************************************
    FraMesAnoBase.Left = 700
    FraMesAnoBase.Top = 120
    FraMesAnoBase.Height = 2100
    FraMesAnoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraMesAnoNavega.Left = 0
    FraMesAnoNavega.Top = 0
    FraMesAnoNavega.Height = 1500
    FraMesAnoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraMesAnoDados.Left = 0
    FraMesAnoDados.Top = 1500
    FraMesAnoDados.Height = 500
    FraMesAnoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraMesAnoBotao.Left = 1000
    FraMesAnoBotao.Top = 2300
    FraMesAnoBotao.Height = 400
    FraMesAnoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdMesAnoFirst.Left = 100
    CmdMesAnoFirst.Top = 500
    CmdMesAnoFirst.Height = 300
    CmdMesAnoFirst.Width = 300
    '****************************************************************************************************************************
    CmdMesAnoPrevious.Left = 100
    CmdMesAnoPrevious.Top = 800
    CmdMesAnoPrevious.Height = 300
    CmdMesAnoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdMesAnoNext.Left = 100
    CmdMesAnoNext.Top = 1100
    CmdMesAnoNext.Height = 300
    CmdMesAnoNext.Width = 300
    '****************************************************************************************************************************
    CmdMesAnoLast.Left = 100
    CmdMesAnoLast.Top = 1400
    CmdMesAnoLast.Height = 300
    CmdMesAnoLast.Width = 300
    '****************************************************************************************************************************
    CmdMesAnoScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollMesAno_Change()
    '****************************************************************************************************************************
    '********************************************* MESANO ***********************************************************************
    '****************************************************************************************************************************
    FraMesAnoNavega.Left = -ScrollMesAno.Value
    FraMesAnoDados.Left = -ScrollMesAno.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 1 Then
        CmdMesAno_Click (0)
    End If
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    'If TxtCodigo  = "" Then TxtCodigo.SetFocus : Exit Sub
    'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
    '****************************************************************************************************************************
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
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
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
        OptCodigo.Visible = True
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivCiapFator.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivCiapFator"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivCiapFator.Show
    End If
    If Button.Key = "CmdImportar" Then
        ImportarFator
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
Private Sub ImportarFator()
    '-----------------------------------------------------------------------------------------------------------------
    Desativa_Botao
    '-----------------------------------------------------------------------------------------------------------------
    Msg = MsgBox("Deseja Importar da Apuração de ICMS" + Chr(13) + "os Fatores Basedo nas Vendas ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        '-------------------------------------------------------------------------------------------------------------
        Screen.MousePointer = vbHourglass
        '-------------------------------------------------------------------------------------------------------------
        SQL = " DELETE LivCiapFatorItem" + Chr(13)
        SQL = SQL + " WHERE MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY"))
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------------------------------------
        SQL = " INSERT INTO LivCiapFator (Codigo,Empresa,Meses)" + Chr(13)
        SQL = SQL + " SELECT '48',Codigo,48 FROM CadEmpresa" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT Codigo,Empresa,Meses FROM  LivCiapFator" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------------------------------------
        SQL = " INSERT INTO LivCiapFatorItem" + Chr(13)
        SQL = SQL + " SELECT '48'," + Chr(13)
        SQL = SQL + " Mes," + Chr(13)
        SQL = SQL + " ROUND(SUM(BaseCalculoIcms) / SUM(ValorContabil),5) AS FATOR," + Chr(13)
        SQL = SQL + " SUM(BaseCalculoIcms) AS Fat_Tributado," + Chr(13)
        SQL = SQL + " SUM(ValorContabil) AS Fat_Bruto," + Chr(13)
        SQL = SQL + " Empresa" + Chr(13)
        SQL = SQL + "        FROM (SELECT Apu.Empresa," + Chr(13)
        SQL = SQL + "                      Apu.Cfop," + Chr(13)
        SQL = SQL + "                      TO_CHAR(Apu.DataEmissao, 'MMYY') AS Mes," + Chr(13)
        SQL = SQL + "                      SUM(Apu.ValorContabil) AS ValorContabil," + Chr(13)
        SQL = SQL + "                      SUM(Apu.BaseCalculoIcms) As BaseCalculoIcms" + Chr(13)
        SQL = SQL + "                 FROM LivSaidaApu Apu," + Chr(13)
        SQL = SQL + "                      LivCfop Cf" + Chr(13)
        SQL = SQL + "                WHERE Cf.Codigo = Apu.Cfop" + Chr(13)
        SQL = SQL + "                  AND DataEmissao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "                  AND Cf.Ciap = 'X'" + Chr(13)
        SQL = SQL + "                  AND Apu.ValorContabil > 0 " + Chr(13)
        SQL = SQL + "               Group By Empresa," + Chr(13)
        SQL = SQL + "                        TO_CHAR(DataEmissao, 'MMYY')," + Chr(13)
        SQL = SQL + "                        CFOP)" + Chr(13)
        SQL = SQL + " GROUP BY Empresa," + Chr(13)
        SQL = SQL + "          Mes" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------------------------------------
        SQL = " INSERT INTO LivCiapFator (Codigo,Empresa,Meses)" + Chr(13)
        SQL = SQL + " SELECT '24',Codigo,24 FROM CadEmpresa" + Chr(13)
        SQL = SQL + " MINUS" + Chr(13)
        SQL = SQL + " SELECT Codigo,Empresa,Meses FROM  LivCiapFator" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------------------------------------
        SQL = " INSERT INTO LivCiapFatorItem" + Chr(13)
        SQL = SQL + " SELECT '24'," + Chr(13)
        SQL = SQL + " Mes," + Chr(13)
        SQL = SQL + " ROUND(SUM(BaseCalculoIcms) / SUM(ValorContabil),5) AS FATOR," + Chr(13)
        SQL = SQL + " SUM(BaseCalculoIcms) AS Fat_Tributado," + Chr(13)
        SQL = SQL + " SUM(ValorContabil) AS Fat_Bruto," + Chr(13)
        SQL = SQL + " Empresa" + Chr(13)
        SQL = SQL + "        FROM (SELECT Apu.Empresa," + Chr(13)
        SQL = SQL + "                      Apu.Cfop," + Chr(13)
        SQL = SQL + "                      TO_CHAR(Apu.DataEmissao, 'MMYY') AS Mes," + Chr(13)
        SQL = SQL + "                      SUM(Apu.ValorContabil) AS ValorContabil," + Chr(13)
        SQL = SQL + "                      SUM(Apu.BaseCalculoIcms) As BaseCalculoIcms" + Chr(13)
        SQL = SQL + "                 FROM LivSaidaApu Apu," + Chr(13)
        SQL = SQL + "                      LivCfop Cf" + Chr(13)
        SQL = SQL + "                WHERE Cf.Codigo = Apu.Cfop" + Chr(13)
        SQL = SQL + "                  AND DataEmissao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + "                  AND Cf.Ciap = 'X'" + Chr(13)
        SQL = SQL + "                  AND Apu.ValorContabil > 0 " + Chr(13)
        SQL = SQL + "               Group By Empresa," + Chr(13)
        SQL = SQL + "                        TO_CHAR(DataEmissao, 'MMYY')," + Chr(13)
        SQL = SQL + "                        CFOP)" + Chr(13)
        SQL = SQL + " GROUP BY Empresa," + Chr(13)
        SQL = SQL + "          Mes" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '-------------------------------------------------------------------------------------------------------------
        SQL = " SELECT Fator FROM LivCiapFatorItem " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("data"), "MMYY")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not TblCons.EOF Then
            MsgBox " Fatores inseridos com sucesso !", vbInformation
        Else
            MsgBox "Fatores não inseridos!" + Chr(13) + "Não foi encontrado apuração de ICMS ou não existe movimentações de venda. Verifique ou insira manualmente!", vbInformation
        End If
        Screen.MousePointer = 0
    End If
    '-----------------------------------------------------------------------------------------------------------------
    Ativa_Botao
    '-----------------------------------------------------------------------------------------------------------------
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = "SELECT Codigo FROM CadLivCiapFator WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblLivCiapFator = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivCiapFator.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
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
    'OptCodigo_Click
    'Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '****************************************************************************************************************************
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
    Limpa_Campos
    'End If
    '****************************************************************************************************************************
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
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
    TblLivCiapFator.MoveFirst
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
    If TblLivCiapFator.BOF Then Exit Sub
    TblLivCiapFator.MovePrevious
    If TblLivCiapFator.BOF Then Exit Sub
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
    If TblLivCiapFator.EOF Then Exit Sub
    TblLivCiapFator.MoveNext
    If TblLivCiapFator.EOF Then Exit Sub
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
    TblLivCiapFator.MoveLast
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
    On Error Resume Next
    Navega.SelStart = TblLivCiapFator.AbsolutePosition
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
    TblLivCiapFator.MoveFirst
    TblLivCiapFator.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivCiapFator" + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM LivCiapFator " + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Codigo"
    Set TblLivCiapFator = AbreTabela.SqlSELECT(SQL)
    TblLivCiapFator.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivCiapFator" + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM LivCiapFator " + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Empresa"
    Set TblLivCiapFator = AbreTabela.SqlSELECT(SQL)
    TblLivCiapFator.MoveFirst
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
Private Sub TxtCodigo_GotFocus()
    If Opcao = "" Then Exit Sub
    'If Opcao = "I" Then
    '    SQL = "SELECT Max(Codigo) AS Codigo FROM LivCiapFator WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    '    Set TblLivCiapFator = AbreTabela.SqlSELECT(SQL)
    '    If IsNull(TblLivCiapFator("Codigo")) Then
    '        TxtCodigo = "1"
    '    Else
    '        TxtCodigo = CStr(Val(TblLivCiapFator("Codigo")) + 1)
    '    End If
    '    MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    'Else
    '    SQL = "SELECT Max(Codigo) AS Codigo FROM LivCiapFator WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    '    Set TblLivCiapFator = AbreTabela.SqlSELECT(SQL)
    '    TxtCodigo = MNull(TblLivCiapFator("Codigo"))
    'End If
    'Set TblLivCiapFator = Nothing
   'TxtCodigo = "48"
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridLivCiapFator.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "I" Then
            Sendkeys "{TAB}"
        Else
            CmdMesAno(0).SetFocus
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    If Not (TxtCodigo = "24" Or TxtCodigo = "48") Then
       TxtCodigo = "48"
    End If
    MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DispLblNavegacao
    SQL = "SELECT Codigo FROM LivCiapFator WHERE Codigo = " + MSqlStr(TxtCodigo) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivCiapFator = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivCiapFator.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Limpa_Campos
            TxtCodigo.SetFocus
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
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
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
        FrmGridEmpresa.Show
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    If TxtCodigo = "" Then Exit Sub
    If TxtEmpresa = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtEmpresa = ""
            TxtCodigo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
'*********************************************************************************************************************************
'************************************************** MESANO ***********************************************************************
'*********************************************************************************************************************************
Private Sub CmdMesAno_GotFocus(Index As Integer)
    ScrollMesAno.Value = 0
    FraMesAnoNavega.Left = 0
End Sub
Private Sub CmdMesAno_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdMesAno_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdMesAno(Index).SetFocus
End Sub
Private Sub CmdMesAno_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If ColunaMesAnoSel = "" Then ColunaMesAnoSel = "Mesano"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCiapFatorItemTmp.Mesano As " + DBGridMesAno.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapFatorItemTmp.Vrsaidas As " + DBGridMesAno.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapFatorItemTmp.Vrsaidasescriturada As " + DBGridMesAno.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivCiapFatorItemTmp.Fator As " + DBGridMesAno.Columns(3).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivCiapFatorItemTmp"
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaMesAnoSel)) <> 0 And UCase(ColunaMesAnoSel) <> UCase("MESANO") Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaMesAnoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",SUBSTR(LivCiapFatorItemTmp.Mesano,3,2),SUBSTR(LivCiapFatorItemTmp.Mesano,1,2)"
        Else
            SQL = SQL + " ORDER BY SUBSTR(LivCiapFatorItemTmp.Mesano,3,2),SUBSTR(LivCiapFatorItemTmp.Mesano,1,2)"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivCiapFatorItem.Close
        On Error GoTo 0
        TblGridLivCiapFatorItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridMesAno.DataSource = TblGridLivCiapFatorItem
        If Not (TblGridLivCiapFatorItem.EOF) Then TblGridLivCiapFatorItem.MoveFirst
        '************************************************************************************************************************
        CmdMesAnoDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridMesAno(0) = "" Then
        TxtGridMesAno(0).SetFocus
        Exit Sub
    End If
    If TxtGridMesAno(0) = "" Then TxtGridMesAno(0).SetFocus: Exit Sub
    If TxtGridMesAno(1) = "" Then TxtGridMesAno(1).SetFocus: Exit Sub
    If TxtGridMesAno(2) = "" Then TxtGridMesAno(2).SetFocus: Exit Sub
    If TxtGridMesAno(3) = "" Then TxtGridMesAno(3).SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCiapFatorItemTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Mesano = " + MSqlStr(TxtGridMesAno(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivCiapFatorItemTmp (" + Chr(13)
        SQL = SQL + " Codigo" + ", " + Chr(13)
        SQL = SQL + " Empresa" + ", " + Chr(13)
        SQL = SQL + " Mesano" + ", " + Chr(13)
        SQL = SQL + " Vrsaidas" + ", " + Chr(13)
        SQL = SQL + " Vrsaidasescriturada" + ", " + Chr(13)
        SQL = SQL + " Fator" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtEmpresa) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridMesAno(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMesAno(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMesAno(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMesAno(3)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayMesAno
    '****************************************************************************************************************************
    For A = 0 To 3
        TxtGridMesAno(A) = ""
    Next A
    TxtGridMesAno(0).SetFocus
End Sub
Private Sub DisplayMesAno()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCiapFatorItemTmp.Mesano As " + DBGridMesAno.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapFatorItemTmp.Vrsaidas As " + DBGridMesAno.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapFatorItemTmp.Vrsaidasescriturada As " + DBGridMesAno.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivCiapFatorItemTmp.Fator As " + DBGridMesAno.Columns(3).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivCiapFatorItemTmp"
    SQL = SQL + " ORDER BY SUBSTR(LivCiapFatorItemTmp.Mesano,3,2),SUBSTR(LivCiapFatorItemTmp.Mesano,1,2)"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCiapFatorItem.Close
    On Error GoTo 0
    TblGridLivCiapFatorItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMesAno.DataSource = TblGridLivCiapFatorItem
    If Not (TblGridLivCiapFatorItem.EOF) Then TblGridLivCiapFatorItem.MoveLast
    '****************************************************************************************************************************
    CmdMesAnoScroll.Min = 1
    If TblGridLivCiapFatorItem.RecordCount > 2 Then
        CmdMesAnoScroll.Max = TblGridLivCiapFatorItem.RecordCount
    Else
        CmdMesAnoScroll.Max = 2
    End If
    CmdMesAnoScroll.Value = CmdMesAnoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMesAnoFirst_Click()
    On Error Resume Next
    If Not (TblGridLivCiapFatorItem.EOF) Then TblGridLivCiapFatorItem.MoveFirst
    CmdMesAnoFirst.SetFocus
    '****************************************************************************************************************************
    CmdMesAnoScroll.Min = 1
    CmdMesAnoScroll.Value = 1
    CmdMesAnoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMesAnoPrevious_Click()
    On Error Resume Next
    If Not TblGridLivCiapFatorItem.BOF Then TblGridLivCiapFatorItem.MovePrevious
    If DBGridMesAno.Row < 0 Then TblGridLivCiapFatorItem.MoveFirst
    CmdMesAnoPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdMesAnoScroll.Value > CmdMesAnoScroll.Min Then CmdMesAnoScroll.Value = CmdMesAnoScroll.Value - 1
    CmdMesAnoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMesAnoNext_Click()
    On Error Resume Next
    If Not TblGridLivCiapFatorItem.EOF Then TblGridLivCiapFatorItem.MoveNext
    If DBGridMesAno.Row < 0 Then TblGridLivCiapFatorItem.MoveLast
    CmdMesAnoNext.SetFocus
    '****************************************************************************************************************************
    If CmdMesAnoScroll.Value > CmdMesAnoScroll.Min Then CmdMesAnoScroll.Value = CmdMesAnoScroll.Value + 1
    CmdMesAnoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMesAnoLast_Click()
    On Error Resume Next
    If Not (TblGridLivCiapFatorItem.EOF) Then TblGridLivCiapFatorItem.MoveLast
    CmdMesAnoLast.SetFocus
    '****************************************************************************************************************************
    CmdMesAnoScroll.Min = 1
    CmdMesAnoScroll.Value = CmdMesAnoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMesAnoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCiapFatorItem.EOF) Then TblGridLivCiapFatorItem.MoveFirst
    For A = 1 To CmdMesAnoScroll.Value - 1
        If Not TblGridLivCiapFatorItem.EOF Then TblGridLivCiapFatorItem.MoveNext
    Next A
    If DBGridMesAno.Row < 0 Then TblGridLivCiapFatorItem.MoveLast
    CmdMesAnoDisp
End Sub
Private Sub CmdMesAnoDisp()
    On Error Resume Next
    ColunaMesAnoSel = DBGridMesAno.Columns(DBGridMesAno.SelStartCol).DataField
    CmdMesAno(2).ToolTipText = "Classificar por " + ColunaMesAnoSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridMesAno(A) = DBGridMesAno.Columns(A)
    Next A
End Sub
Private Sub DBGridMesAno_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaMesAnoSel = DBGridMesAno.Columns(DBGridMesAno.SelStartCol).DataField
    CmdMesAno(2).ToolTipText = "Classificar por " + ColunaMesAnoSel
    On Error Resume Next
    For A = 0 To 3
        TxtGridMesAno(A) = DBGridMesAno.Columns(A)
    Next A
    TxtGridMesAno(0).SetFocus
End Sub
Private Sub TxtGridMesAno_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    TxtGridMesAno(Index).SelStart = 0
    TxtGridMesAno(Index).SelLength = Len(TxtGridMesAno(Index))
    TxtGridMesAno(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridMesAno(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollMesAno.Value = ScrollPosicao
    FraMesAnoNavega.Left = -ScrollMesAno.Value
End Sub
Private Sub TxtGridMesAno_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridMesAno_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridMesAno(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 3 Then
            CmdMesAno(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 1 Or Index = 2 Or Index = 3 Then
        If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
        If KeyAscii = Asc(",") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridMesAno_LostFocus(Index As Integer)
    Dim Masc(3) As String
    Masc(0) = "####"                    'Mesano
    Masc(1) = "999999999999#,##"        'Vrsaidas
    Masc(2) = "999999999999#,##"        'Vrsaidasescriturada
    Masc(3) = "99999999#,########"         'Fator
    TxtGridMesAno(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridMesAno(0) = "" And FocoPoint = False Then
        For A = 0 To 3
            TxtGridMesAno(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridMesAno(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridMesAno(Index): Mascara: TxtGridMesAno(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivCiapFatorItemTmp.Mesano As " + DBGridMesAno.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapFatorItemTmp.Vrsaidas As " + DBGridMesAno.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapFatorItemTmp.Vrsaidasescriturada As " + DBGridMesAno.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " LivCiapFatorItemTmp.Fator As " + DBGridMesAno.Columns(3).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivCiapFatorItemTmp"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " LivCiapFatorItemTmp.Mesano = " + MSqlStr(TxtGridMesAno(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 3
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridMesAno(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridMesAno(A): Mascara: TxtGridMesAno(A) = MascRet
                        End If
                    Else
                        TxtGridMesAno(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 0 Then
            If Left(TxtGridMesAno(Index), 2) < "01" Or Left(TxtGridMesAno(Index), 2) > "12" Then
                MsgBox "Mês Ano Invalido", vbExclamation, "Atenção !!!"
                TxtGridMesAno(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
        End If
        If Index = 1 Or Index = 2 Then
            If MVal(TxtGridMesAno(2)) <> 0 Then
                Fator# = MVal(TxtGridMesAno(1)) / MVal(TxtGridMesAno(2))
            Else
                If MVal(TxtGridMesAno(1)) <> 0 And MVal(TxtGridMesAno(2)) <> 0 Then
                   Fator# = 0
                Else
                   Fator# = MVal(TxtGridMesAno(3))
                End If
            End If
            TxtGridMesAno(3) = MFormat(Fator#, "99999999#,########")
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
