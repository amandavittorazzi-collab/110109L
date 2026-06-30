VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmVendaTransportador 
   Caption         =   "Cadastro de Transportadores para Faturamento de Vendas"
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
   Icon            =   "FrmVendaTransportador.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   30
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.Frame FraTransportadorPrincipal 
         Height          =   3075
         Left            =   360
         TabIndex        =   26
         Top             =   1890
         Width           =   10605
         Begin VB.Frame FraTransportador 
            Caption         =   "FraTransportador"
            Height          =   2800
            Left            =   150
            TabIndex        =   27
            Top             =   180
            Width           =   10300
            Begin VB.CommandButton CmdTransportadorFirst 
               Height          =   300
               Left            =   120
               Picture         =   "FrmVendaTransportador.frx":030A
               Style           =   1  'Graphical
               TabIndex        =   53
               Top             =   720
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdTransportadorPrevious 
               Height          =   300
               Left            =   120
               Picture         =   "FrmVendaTransportador.frx":0BD4
               Style           =   1  'Graphical
               TabIndex        =   52
               Top             =   1020
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdTransportadorNext 
               Height          =   300
               Left            =   120
               Picture         =   "FrmVendaTransportador.frx":149E
               Style           =   1  'Graphical
               TabIndex        =   51
               Top             =   1320
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdTransportadorLast 
               Height          =   300
               Left            =   120
               Picture         =   "FrmVendaTransportador.frx":1D68
               Style           =   1  'Graphical
               TabIndex        =   50
               Top             =   1620
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.Frame FraTransportadorBase 
               Caption         =   "FraTransportadorBase"
               Height          =   2100
               Left            =   510
               TabIndex        =   28
               Top             =   150
               Width           =   9600
               Begin VB.Frame FraTransportadorDados 
                  Caption         =   "                                                                                           FraTransportadorDados"
                  Height          =   465
                  Left            =   240
                  TabIndex        =   33
                  Top             =   1440
                  Width           =   13300
                  Begin VB.TextBox TxtGridTransportador 
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     MaxLength       =   8
                     TabIndex        =   36
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTransportador 
                     Height          =   285
                     Index           =   1
                     Left            =   660
                     MaxLength       =   30
                     TabIndex        =   35
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTransportador 
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   34
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.Label Label1 
                     AutoSize        =   -1  'True
                     Caption         =   "Digite AAA-0000 para indefinido"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   6
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H000000C0&
                     Height          =   150
                     Left            =   6030
                     TabIndex        =   49
                     Top             =   75
                     Width           =   1620
                  End
               End
               Begin VB.Frame FraTransportadorNavega 
                  Caption         =   "FraTransportadorNavega"
                  Height          =   1215
                  Left            =   150
                  TabIndex        =   29
                  Top             =   270
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridTransportador 
                     Bindings        =   "FrmVendaTransportador.frx":2632
                     Height          =   1266
                     Left            =   90
                     TabIndex        =   37
                     Top             =   270
                     Width           =   13200
                     _ExtentX        =   23283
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
                     ColumnCount     =   3
                     BeginProperty Column00 
                        DataField       =   "Transportador"
                        Caption         =   "Transp"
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
                        DataField       =   "Motorista"
                        Caption         =   "Motorista"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   0
                           Format          =   "dd/MM/yyyy"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   0
                        EndProperty
                     EndProperty
                     BeginProperty Column02 
                        DataField       =   "Placa"
                        Caption         =   "Placa"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   0
                           Format          =   "dd/MM/yyyy"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   0
                        EndProperty
                     EndProperty
                     SplitCount      =   1
                     BeginProperty Split0 
                        ScrollBars      =   0
                        BeginProperty Column00 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   555,024
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   3495,118
                        EndProperty
                        BeginProperty Column02 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1200,189
                        EndProperty
                     EndProperty
                  End
               End
            End
            Begin VB.Frame FraTransportadorBotao 
               Height          =   435
               Left            =   1000
               TabIndex        =   30
               Top             =   2280
               Width           =   915
               Begin Threed.SSCommand CmdTransportador 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   31
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmVendaTransportador.frx":2652
               End
               Begin Threed.SSCommand CmdTransportador 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   32
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmVendaTransportador.frx":296C
               End
            End
            Begin VB.HScrollBar ScrollTransportador 
               Height          =   255
               LargeChange     =   1100
               Left            =   2130
               Max             =   100
               SmallChange     =   600
               TabIndex        =   38
               Top             =   2340
               Width           =   7995
            End
         End
      End
      Begin VB.TextBox TxtContaContabil 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1065
         MaxLength       =   5
         TabIndex        =   6
         Top             =   500
         Width           =   700
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1065
         MaxLength       =   7
         TabIndex        =   2
         Top             =   180
         Width           =   907
      End
      Begin VB.TextBox TxtTipo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   7500
         MaxLength       =   2
         TabIndex        =   14
         Top             =   500
         Width           =   400
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   7500
         MaxLength       =   30
         TabIndex        =   12
         Top             =   210
         Width           =   3630
      End
      Begin VB.TextBox TxtRazao 
         Height          =   285
         Left            =   1065
         MaxLength       =   70
         TabIndex        =   17
         Top             =   795
         Width           =   7900
      End
      Begin VB.TextBox TxtCep 
         Height          =   285
         Left            =   1065
         MaxLength       =   8
         TabIndex        =   19
         Top             =   1110
         Width           =   1023
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   285
         Left            =   1065
         MaxLength       =   50
         TabIndex        =   22
         Top             =   1400
         Width           =   5895
      End
      Begin VB.TextBox TxtNumero 
         Height          =   285
         Left            =   6990
         MaxLength       =   6
         TabIndex        =   23
         Top             =   1400
         Width           =   1020
      End
      Begin VB.TextBox TxtBairro 
         Height          =   285
         Left            =   8700
         MaxLength       =   20
         TabIndex        =   25
         Top             =   1400
         Width           =   2415
      End
      Begin VB.TextBox TxtFisJur 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2910
         MaxLength       =   1
         TabIndex        =   4
         Top             =   200
         Width           =   235
      End
      Begin VB.TextBox TxtIERG 
         Height          =   285
         Left            =   4410
         MaxLength       =   18
         TabIndex        =   10
         Top             =   500
         Width           =   2183
      End
      Begin VB.TextBox TxtCNPJCPF 
         Height          =   285
         Left            =   4410
         MaxLength       =   18
         TabIndex        =   8
         Top             =   200
         Width           =   2183
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   39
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
         TabIndex        =   40
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaTransportador.frx":2AC6
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   41
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaTransportador.frx":3218
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   42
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
         TabIndex        =   43
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaTransportador.frx":396A
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   44
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVendaTransportador.frx":40BC
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   45
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmVendaTransportador.frx":480E
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Código"
         Height          =   195
         Left            =   5535
         TabIndex        =   46
         Top             =   5220
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Razão Social"
         Height          =   195
         Left            =   6750
         TabIndex        =   47
         Top             =   5220
         Width           =   1485
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10950
         Top             =   90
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
         Left            =   10770
         Top             =   5280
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
               Picture         =   "FrmVendaTransportador.frx":4DA8
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":50C4
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":53E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":56FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":5FD8
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":62F4
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":6748
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":6B9C
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVendaTransportador.frx":6EB8
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblContaContabil 
         AutoSize        =   -1  'True
         Caption         =   "&Contabil :"
         Height          =   210
         Left            =   120
         TabIndex        =   5
         Top             =   495
         Width           =   660
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "C&odigo :"
         Height          =   210
         Left            =   120
         TabIndex        =   1
         Top             =   195
         Width           =   585
      End
      Begin VB.Label LblTipo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo :"
         Height          =   210
         Left            =   6870
         TabIndex        =   13
         Top             =   495
         Width           =   390
      End
      Begin VB.Label LblTipoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   7920
         TabIndex        =   15
         Top             =   500
         Width           =   3210
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   6900
         TabIndex        =   11
         Top             =   195
         Width           =   495
      End
      Begin VB.Label LblRazao 
         AutoSize        =   -1  'True
         Caption         =   "R.Social:"
         Height          =   210
         Left            =   120
         TabIndex        =   16
         Top             =   795
         Width           =   630
      End
      Begin VB.Label LblCep 
         AutoSize        =   -1  'True
         Caption         =   "Ce&p :"
         Height          =   210
         Left            =   120
         TabIndex        =   18
         Top             =   1095
         Width           =   375
      End
      Begin VB.Label LblCepDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2085
         TabIndex        =   20
         Top             =   1095
         Width           =   5925
      End
      Begin VB.Label LblEndereço 
         AutoSize        =   -1  'True
         Caption         =   "En&dereço :"
         Height          =   210
         Left            =   120
         TabIndex        =   21
         Top             =   1395
         Width           =   780
      End
      Begin VB.Label LblBairro 
         AutoSize        =   -1  'True
         Caption         =   "&Bairro :"
         Height          =   210
         Left            =   8055
         TabIndex        =   24
         Top             =   1395
         Width           =   525
      End
      Begin VB.Label LblFisJur 
         AutoSize        =   -1  'True
         Caption         =   "&Fis/Jur :"
         Height          =   210
         Left            =   2325
         TabIndex        =   3
         Top             =   195
         Width           =   570
      End
      Begin VB.Label LblIERG 
         AutoSize        =   -1  'True
         Caption         =   "Inscr.Est :"
         Height          =   210
         Left            =   3450
         TabIndex        =   9
         Top             =   495
         Width           =   720
      End
      Begin VB.Label LblCNPJCPF 
         AutoSize        =   -1  'True
         Caption         =   "CNP&J/CPF :"
         Height          =   210
         Left            =   3450
         TabIndex        =   7
         Top             =   195
         Width           =   795
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   48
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
         NumButtons      =   9
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVinc"
            Object.ToolTipText     =   "Vincular Transportador ao Pedido"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmVendaTransportador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblFornecedorAux As Recordset
Dim TblFornecedor As Recordset
Dim Codigo As String
Dim TabelaCriada As String
'*********************************************************************************************************************************
'************************************************** TRANSPORTADOR ****************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridVendaTransportador As Recordset
Attribute TblGridVendaTransportador.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    '********************************************* TRANSPORTADOR ****************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "VendaTransportadorTmp"
    IndiceTmp = "Transportador"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* TRANSPORTADOR ****************************************************************
    '****************************************************************************************************************************
    Set TblGridVendaTransportador = New Recordset
    '****************************************************************************************************************************
    PosicionarGrid
    Screen.MousePointer = 0
    Ativa_Botao
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadFornecedorTipo WHERE Codigo = " + AspTip + "00" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO CadFornecedorTipo (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Nome" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + AspTip + "00" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "NÃO DEFINIDO" + AspTip + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + AspTip + "00000-0" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO CadFornecedor (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Tipo" + ", " + Chr(13)
        SQL = SQL + "Nome" + ", " + Chr(13)
        SQL = SQL + "Razao" + ", " + Chr(13)
        SQL = SQL + "CnpjCpf" + ", " + Chr(13)
        SQL = SQL + "IeRg " + ", " + Chr(13)
        SQL = SQL + "Cep  " + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + AspTip + "00000-0" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "00" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + " " + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + " " + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + " " + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + " " + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "00000000" + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM VendaTransportador WHERE Chave = " + AspTip + "00000-0/000" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO VendaTransportador (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Transportador" + ", " + Chr(13)
        SQL = SQL + "Motorista" + ", " + Chr(13)
        SQL = SQL + "Placa" + ", " + Chr(13)
        SQL = SQL + "Chave " + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + AspTip + "00000-0" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "000" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "O PROPRIO" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "        " + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "00000-0/000" + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Fornecedores"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Fornecedores"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    '****************************************************************************************************************************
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
    OptNome.Visible = False
    Opcao = ""
    MensStatusBar ""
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
    FraTransportador.Enabled = True
    TxtCodigo.Enabled = True
    TxtTipo.Enabled = True
    TxtNome.Enabled = True
    TxtRazao.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtBairro.Enabled = True
    TxtFisJur.Enabled = True
    TxtContaContabil.Enabled = True
    TxtIerg.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtTipo.Locked = True
    TxtNome.Locked = True
    TxtRazao.Locked = True
    TxtCep.Locked = True
    TxtEndereco.Locked = True
    TxtNumero.Locked = True
    TxtBairro.Locked = True
    TxtFisJur.Locked = True
    TxtContaContabil.Locked = True
    TxtIerg.Locked = True
    TxtCnpjCpf.Locked = True
End Sub
Private Sub Desativa_Campos()
    FraTransportador.Enabled = False
    TxtCodigo.Enabled = False
    TxtTipo.Enabled = False
    TxtNome.Enabled = False
    TxtRazao.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtBairro.Enabled = False
    TxtFisJur.Enabled = False
    TxtContaContabil.Enabled = False
    TxtIerg.Enabled = False
    TxtCnpjCpf.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + AspTip + TblFornecedor("Codigo") + AspTip
    Set TblFornecedorAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblFornecedorAux("Codigo"))) Then TxtCodigo = TblFornecedorAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblFornecedorAux("Tipo"))) Then TxtTipo = TblFornecedorAux("Tipo") Else TxtTipo = ""
    If Not (IsNull(TblFornecedorAux("Nome"))) Then TxtNome = TblFornecedorAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblFornecedorAux("Razao"))) Then TxtRazao = TblFornecedorAux("Razao") Else TxtRazao = ""
    If Not (IsNull(TblFornecedorAux("Cep"))) Then TxtCep = TblFornecedorAux("Cep") Else TxtCep = ""
    If Not (IsNull(TblFornecedorAux("Endereco"))) Then TxtEndereco = TblFornecedorAux("Endereco") Else TxtEndereco = ""
    If Not (IsNull(TblFornecedorAux("Numero"))) Then TxtNumero = TblFornecedorAux("Numero") Else TxtNumero = ""
    If Not (IsNull(TblFornecedorAux("Bairro"))) Then TxtBairro = TblFornecedorAux("Bairro") Else TxtBairro = ""
    If Not (IsNull(TblFornecedorAux("FisJur"))) Then TxtFisJur = TblFornecedorAux("FisJur") Else TxtFisJur = ""
    If Not (IsNull(TblFornecedorAux("ContaContabil"))) Then TxtContaContabil = TblFornecedorAux("ContaContabil") Else TxtContaContabil = ""
    If Not (IsNull(TblFornecedorAux("IERG"))) Then TxtIerg = TblFornecedorAux("IERG") Else TxtIerg = ""
    If Not (IsNull(TblFornecedorAux("CNPJCPF"))) Then TxtCnpjCpf = TblFornecedorAux("CNPJCPF") Else TxtCnpjCpf = ""
    DescricaoTipo
    DescricaoCep
    Codigo = TxtCodigo
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayTransportador
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = "SELECT Chave FROM VendaTransportadorTmp"
    SQL = SQL + " WHERE Chave = " + AspTip + TxtCodigo + "/000" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        SQL = "INSERT INTO VendaTransportadorTmp (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Transportador" + ", " + Chr(13)
        SQL = SQL + "Motorista" + ", " + Chr(13)
        SQL = SQL + "Placa" + ", " + Chr(13)
        SQL = SQL + "Chave " + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + AspTip + "000" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "O PROPRIO" + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + "        " + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + TxtCodigo + "/000" + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = "UPDATE VendaTransportadorTmp SET "
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + "," + Chr(13)
        SQL = SQL + " Transportador = " + AspTip + "000" + AspTip + "," + Chr(13)
        SQL = SQL + " Motorista = " + AspTip + "O PROPRIO" + AspTip + "," + Chr(13)
        SQL = SQL + " Placa = " + AspTip + "        " + AspTip + "," + Chr(13)
        SQL = SQL + " Chave = " + AspTip + TxtCodigo + "/000" + AspTip
        SQL = SQL + " WHERE Chave = " + AspTip + TxtCodigo + "/000" + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    'AJUSTANDO CHAVE
    '****************************************************************************************************************************
    SQL = "DELETE VendaTransportador " + Chr(13)
    SQL = SQL + " WHERE SUBSTR(Chave,1,7) <> Codigo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    'EXCLUINDO DUPLOS
    '****************************************************************************************************************************
          SQL = " DELETE VendaTransportador" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ROWID IN (" + Chr(13)
    SQL = SQL + "          SELECT Max(ROWID)" + Chr(13)
    SQL = SQL + "          FROM VendaTransportador" + Chr(13)
    SQL = SQL + "          WHERE (Chave)" + Chr(13)
    SQL = SQL + "                          IN (SELECT Chave" + Chr(13)
    SQL = SQL + "                              FROM VendaTransportador" + Chr(13)
    SQL = SQL + "                              GROUP BY Chave" + Chr(13)
    SQL = SQL + "                              HAVING COUNT(*) >1)" + Chr(13)
    SQL = SQL + "          GROUP BY Codigo,Chave" + Chr(13)
    SQL = SQL + "          )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    'INCLUINDO
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaTransportador " + Chr(13)
    SQL = SQL + " SELECT * FROM VendaTransportadorTmp" + Chr(13)
    SQL = SQL + " WHERE Chave NOT IN (SELECT Chave FROM VendaTransportador)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM VendaTransportadorTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "UPDATE VendaTransportador SET "
            SQL = SQL + " Transportador = " + MSqlStr(TblCons("Transportador")) + "," + Chr(13)
            SQL = SQL + " Motorista = " + MSqlStr(TblCons("Motorista")) + "," + Chr(13)
            SQL = SQL + " Placa = " + MSqlStr(TblCons("Placa")) + " " + Chr(13)
            SQL = SQL + " WHERE Chave = " + MSqlStr(TblCons("Chave"))
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
1000
    '****************************************************************************************************************************
    'EXCLUINDO DUPLOS
    '****************************************************************************************************************************
          SQL = " DELETE VendaTransportador" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ROWID IN (" + Chr(13)
    SQL = SQL + "          SELECT Max(ROWID)" + Chr(13)
    SQL = SQL + "          FROM VendaTransportador" + Chr(13)
    SQL = SQL + "          WHERE (Chave)" + Chr(13)
    SQL = SQL + "                          IN (SELECT Chave" + Chr(13)
    SQL = SQL + "                              FROM VendaTransportador" + Chr(13)
    SQL = SQL + "                              GROUP BY Chave" + Chr(13)
    SQL = SQL + "                              HAVING COUNT(*) >1)" + Chr(13)
    SQL = SQL + "          GROUP BY Codigo,Chave" + Chr(13)
    SQL = SQL + "          )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM" + Chr(13)
    SQL = SQL + "(SELECT Chave" + Chr(13)
    SQL = SQL + " FROM VendaTransportador" + Chr(13)
    SQL = SQL + " GROUP BY Chave" + Chr(13)
    SQL = SQL + " HAVING COUNT(*) >1" + Chr(13)
    SQL = SQL + ")"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
        Set TblCons = Nothing
        GoTo 1000
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '****************************************************************************************************************************
    '********************************************* TRANSPORTADOR ****************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaTransportadorTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaTransportadorTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " VendaTransportador " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtTipo = ""
    TxtNome = ""
    TxtRazao = ""
    TxtCep = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtBairro = ""
    TxtFisJur = ""
    TxtContaContabil = ""
    TxtIerg = ""
    TxtCnpjCpf = ""
    LblTipoDescricao.Caption = ""
    LblCepDescricao.Caption = ""
    FocoPoint = False
    '****************************************************************************************************************************
    '********************************************* TRANSPORTADOR ****************************************************************
    '****************************************************************************************************************************
    ScrollTransportador.Value = 0
    For A = 0 To 2
        TxtGridTransportador(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE VendaTransportadorTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaTransportador.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridVendaTransportador.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridTransportador.DataSource = TblGridVendaTransportador
    '****************************************************************************************************************************
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Gravar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        On Error Resume Next
        CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptCodigo.Visible = True
        OptNome.Visible = True
        Navega.Visible = True
        Screen.MousePointer = vbHourglass
        SQL = "SELECT Count(*) FROM CadFornecedor "
        SQL = SQL + " WHERE "
        SQL = SQL + " Ativo = " + MSqlStr("X")
        SQL = SQL + " AND "
        SQL = SQL + " Codigo IN (SELECT Codigo FROM VendaTransportador)"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = "SELECT * FROM CadFornecedor "
        SQL = SQL + " WHERE "
        SQL = SQL + " Ativo = " + MSqlStr("X")
        SQL = SQL + " AND "
        SQL = SQL + " Codigo IN (SELECT Codigo FROM VendaTransportador)"
        SQL = SQL + " ORDER BY Codigo"
        Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
        Navega.Min = 1
        Navega.SelStart = 1
        TblFornecedor.MoveFirst
        Ler_Tabela
        Proximo.SetFocus
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "VendaTransportador.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de Transportador"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdVinc" Then
        Vincular
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridVendaTransportador.Show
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
        If Codigo <> TxtCodigo Then
            TblFornecedor.MoveFirst
            TblFornecedor.Find "Codigo = " + MSqlStr(TxtCodigo)
            If Not (TblFornecedor.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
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
    OptCodigo_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    Gravar_Tabela
    Limpa_Campos
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblFornecedor.MoveFirst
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
    If TblFornecedor.BOF Then Exit Sub
    TblFornecedor.MovePrevious
    If TblFornecedor.BOF Then Exit Sub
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
    If TblFornecedor.EOF Then Exit Sub
    TblFornecedor.MoveNext
    If TblFornecedor.EOF Then Exit Sub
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
    TblFornecedor.MoveLast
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
    Navega.SelStart = TblFornecedor.AbsolutePosition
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
    TblFornecedor.MoveFirst
    TblFornecedor.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    On Error GoTo 1000
    SQL = "SELECT * FROM CadFornecedor "
    SQL = SQL + " WHERE "
    SQL = SQL + " Ativo = " + MSqlStr("X")
    SQL = SQL + " AND "
    SQL = SQL + " Codigo IN (SELECT Codigo FROM VendaTransportador)"
    SQL = SQL + " ORDER BY Codigo"
    Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    TblFornecedor.MoveFirst
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
1000
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    On Error GoTo 1000
    SQL = "SELECT * FROM CadFornecedor"
    SQL = SQL + " WHERE "
    SQL = SQL + " Ativo = " + MSqlStr("X")
    SQL = SQL + " AND "
    SQL = SQL + " Codigo IN (SELECT Codigo FROM VendaTransportador)"
    SQL = SQL + " ORDER BY Razao"
    Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    TblFornecedor.MoveFirst
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
1000
End Sub
Private Sub OptNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F1]-Fornec   [F9]-Transp"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        If KeyCode = vbKeyF1 Then FrmGridCadFornecedor.Show
        If KeyCode = vbKeyF9 Then FrmGridVendaTransportador.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then CmdTransportador(0).SetFocus
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdTransportador(0).SetFocus
    If KeyAscii = Asc("'") Then KeyAscii = 0
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    If TlbOpcoes.Buttons(9).Enabled = True Then Exit Sub
    MensStatusBar ""
    MascTip = "#####": MascCpo = Left(TxtCodigo, 5): Mascara: TxtCodigo = MascRet
    If Val(Left(TxtCodigo, 5)) > 32767 Then
        MsgBox "Código Invalido", vbInformation, "Atenção ! ! !"
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If TxtCodigo = "00000" Then
        TxtCodigo = "00000-0"
    Else
        MCalcDac
    End If
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo <> "00000-0" Then
        If MVal(TxtCodigo) = 0 Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
    End If
    SQL = "SELECT Codigo, Nome, Ativo  FROM CadFornecedor WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblFornecedor = AbreTabela.SqlSELECT(SQL)
    If Not (TblFornecedor.EOF) Then
        If TxtCodigo <> "00000-0" Then
            If IsNull(TblFornecedor("Ativo")) Then
                Ler_Tabela
                MsgBox "FORNECEDOR DESATIVADO !!!", vbExclamation, "Atenção ! ! !"
            End If
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção ! ! !"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
1000
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub TxtTipo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipo = ""
        FocoPoint = True
        Set Foco = Me.TxtTipo
        FrmGridCadFornecedorTipo.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipo) <> 0 Then
        MascTip = "##": MascCpo = TxtTipo: Mascara: TxtTipo = MascRet
    End If
    DescricaoTipo
End Sub
Private Sub DescricaoTipo()
    On Error Resume Next
    SQL = "SELECT * FROM CadFornecedorTipo WHERE Codigo = " + AspTip + TxtTipo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoDescricao.Caption = ""
        If TxtTipo <> "" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtTipo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
    TxtNome = Trim(TxtNome)
    If TxtNome <> "" Then
        If Left(TxtNome, 1) >= "0" And Left(TxtNome, 1) <= "9" Then
            TxtNome = Chr(176) + Trim(TxtNome)
        End If
    End If
End Sub
Private Sub TxtRazao_GotFocus()
    If TxtRazao = "" And Opcao = "I" Then TxtRazao = TxtNome
    TxtRazao.SelStart = 0
    TxtRazao.SelLength = Len(TxtRazao)
    TxtRazao.BackColor = &H80000016
End Sub
Private Sub TxtRazao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRazao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtRazao_LostFocus()
    TxtRazao.BackColor = &H80000005
    TxtRazao = Trim(TxtRazao)
    If TxtRazao <> "" Then
        If Left(TxtRazao, 1) >= "0" And Left(TxtRazao, 1) <= "9" Then
            TxtRazao = Chr(176) + Trim(TxtRazao)
        End If
    End If
End Sub
Private Sub TxtCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCep.SelStart = 0
    TxtCep.SelLength = Len(TxtCep)
    TxtCep.BackColor = &H80000016
End Sub
Private Sub TxtCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        Set Foco = Me.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCep_LostFocus()
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
    End If
    DescricaoCep
    TxtCep.BackColor = &H80000005
End Sub
Private Sub DescricaoCep()
    CepPadrao = TxtCep: VerCepPadrao
    SQL = "SELECT * FROM Cep WHERE Codigo = " + AspTip + TxtCep + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And Trim(TxtEndereco) = "" Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And Trim(TxtBairro) = "" Then TxtBairro = TblCons("Bairro")
        IeUf = TblCons("Uf")
        IeIns = TxtIerg
    Else
        LblCepDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Não Cadastrado", vbExclamation, "Atenção ! ! !"
                If Opcao = "A" Then TxtCep = ""
                TxtCep.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
End Sub
Private Sub TxtNumero_GotFocus()
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
    TxtBairro.BackColor = &H80000016
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtCadastro_GotFocus()
    If TxtCadastro = "" And (Opcao = "I" Or Opcao = "A") Then TxtCadastro = Format(Date, "DD/MM/YYYY")
    TxtCadastro.SelStart = 0
    TxtCadastro.SelLength = Len(TxtCadastro)
    TxtCadastro.BackColor = &H80000016
End Sub
Private Sub TxtCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCadastro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub MCalcDac()
    If MVal(TxtCodigo) = 0 Then TxtCodigo = "": Exit Sub
    Calcular = 0: WZA = Left(TxtCodigo, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtCodigo = Left(TxtCodigo, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* TRANSPORTADOR ****************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollTransportador.Min = 0
    ScrollTransportador.Value = 0
    ScrollTransportador.Max = 0
    For A = 0 To 2
        TxtGridTransportador(A).Alignment = DBGridTransportador.Columns(A).Alignment
        TxtGridTransportador(A).Top = 0
        TxtGridTransportador(A).Left = PosL
        TxtGridTransportador(A).Width = DBGridTransportador.Columns(A).Width
        ScrollTransportador.Max = ScrollTransportador.Max + DBGridTransportador.Columns(A).Width
        PosL = PosL + DBGridTransportador.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraTransportadorPrincipal.Caption = ""
    FraTransportador.Caption = ""
    FraTransportadorBase.Caption = ""
    FraTransportadorNavega.Caption = ""
    FraTransportadorDados.Caption = ""
    FraTransportadorBase.BorderStyle = 0
    FraTransportadorNavega.BorderStyle = 0
    FraTransportadorDados.BorderStyle = 0
    FraTransportadorBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridTransportador.Left = 100
    DBGridTransportador.Top = 50
    DBGridTransportador.Height = 1420
    DBGridTransportador.Width = PosL
    '****************************************************************************************************************************
    FraTransportador.Left = 100
    FraTransportador.Top = 150
    FraTransportador.Height = 2800
    FraTransportador.Width = 10300
    '****************************************************************************************************************************
    FraTransportadorBase.Left = 500
    FraTransportadorBase.Top = 120
    FraTransportadorBase.Height = 2100
    FraTransportadorBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraTransportadorNavega.Left = 0
    FraTransportadorNavega.Top = 0
    FraTransportadorNavega.Height = 1500
    FraTransportadorNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraTransportadorDados.Left = 0
    FraTransportadorDados.Top = 1500
    FraTransportadorDados.Height = 500
    FraTransportadorDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraTransportadorBotao.Left = 1000
    FraTransportadorBotao.Top = 2300
    FraTransportadorBotao.Height = 400
    FraTransportadorBotao.Width = 950
    '****************************************************************************************************************************
    CmdTransportadorFirst.Left = 100
    CmdTransportadorFirst.Top = 500
    CmdTransportadorFirst.Height = 300
    CmdTransportadorFirst.Width = 300
    '****************************************************************************************************************************
    CmdTransportadorPrevious.Left = 100
    CmdTransportadorPrevious.Top = 800
    CmdTransportadorPrevious.Height = 300
    CmdTransportadorPrevious.Width = 300
    '****************************************************************************************************************************
    CmdTransportadorNext.Left = 100
    CmdTransportadorNext.Top = 1100
    CmdTransportadorNext.Height = 300
    CmdTransportadorNext.Width = 300
    '****************************************************************************************************************************
    CmdTransportadorLast.Left = 100
    CmdTransportadorLast.Top = 1400
    CmdTransportadorLast.Height = 300
    CmdTransportadorLast.Width = 300
    '****************************************************************************************************************************
End Sub
Private Sub ScrollTransportador_Change()
    FraTransportadorNavega.Left = -ScrollTransportador.Value + 60
    FraTransportadorDados.Left = -ScrollTransportador.Value + 60
End Sub
'*********************************************************************************************************************************
'************************************************** TRANSPORTADOR ****************************************************************
'*********************************************************************************************************************************
Private Sub CmdTransportador_GotFocus(Index As Integer)
    ScrollTransportador.Value = 0
    FraTransportadorNavega.Left = 0
End Sub
Private Sub CmdTransportador_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdTransportador_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdTransportador(Index).SetFocus
End Sub
Private Sub CmdTransportador_Click(Index As Integer)
    If TxtGridTransportador(0) = "" Then
        TxtGridTransportador(0).SetFocus
        Exit Sub
    End If
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE VendaTransportadorTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Transportador = " + AspTip + TxtGridTransportador(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO VendaTransportadorTmp (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Transportador" + ", " + Chr(13)
        SQL = SQL + "Motorista" + ", " + Chr(13)
        SQL = SQL + "Placa" + ", " + Chr(13)
        SQL = SQL + "Chave " + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridTransportador(0) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridTransportador(1) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridTransportador(2) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + TxtCodigo + "/" + TxtGridTransportador(0) + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayTransportador
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridTransportador(A) = ""
    Next A
    TxtGridTransportador(0).SetFocus
End Sub
Private Sub DisplayTransportador()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " VendaTransportadorTmp.Transportador AS " + DBGridTransportador.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " VendaTransportadorTmp.Motorista AS " + DBGridTransportador.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " VendaTransportadorTmp.Placa AS " + DBGridTransportador.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " VendaTransportadorTmp"
    SQL = SQL + " ORDER BY VendaTransportadorTmp.Transportador"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridVendaTransportador.Close
    On Error GoTo 0
    TblGridVendaTransportador.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridTransportador.DataSource = TblGridVendaTransportador
    If Not (TblGridVendaTransportador.EOF) Then TblGridVendaTransportador.MoveLast
End Sub
Private Sub CmdTransportadorFirst_Click()
    If Not (TblGridVendaTransportador.EOF) Then TblGridVendaTransportador.MoveFirst
    CmdTransportadorFirst.SetFocus
End Sub
Private Sub CmdTransportadorPrevious_Click()
    On Error Resume Next
    If Not TblGridVendaTransportador.BOF Then TblGridVendaTransportador.MovePrevious
    If DBGridTransportador.Row < 0 Then TblGridVendaTransportador.MoveFirst
    CmdTransportadorPrevious.SetFocus
End Sub
Private Sub CmdTransportadorNext_Click()
    If Not TblGridVendaTransportador.EOF Then TblGridVendaTransportador.MoveNext
    If DBGridTransportador.Row < 0 Then TblGridVendaTransportador.MoveLast
    CmdTransportadorNext.SetFocus
End Sub
Private Sub CmdTransportadorLast_Click()
    If Not (TblGridVendaTransportador.EOF) Then TblGridVendaTransportador.MoveLast
    CmdTransportadorLast.SetFocus
End Sub
Private Sub DBGridTransportador_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 2
        TxtGridTransportador(A) = DBGridTransportador.Columns(A)
    Next A
    TxtGridTransportador(0).SetFocus
End Sub
Private Sub TxtGridTransportador_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
     If Index = 0 Then
         TxtGridTransportador(0).ToolTipText = "Transportador automático - Branquear para Sair"
         If (TxtGridTransportador(Index) = "" Or MVal(TxtGridTransportador(Index)) = 0) Then
            SQL = "SELECT Max(Transportador) FROM VendaTransportadorTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                Transportador = 1
            Else
                Transportador = TblCons(0) + 1
            End If
            Set TblCons = Nothing
            TxtGridTransportador(0) = MFormat(Transportador, "###")
            '****************************************************************************************************************************
            SQL = "SELECT Max(Transportador) FROM VendaTransportadorTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
             If Transportador < TblCons(0) + 1 Then
                Transportador = TblCons(0) + 1
                TxtGridTransportador(0) = MFormat(Transportador, "###")
             End If
            End If
            Set TblCons = Nothing
        End If
    End If
  
    TxtGridTransportador(Index).SelStart = 0
    TxtGridTransportador(Index).SelLength = Len(TxtGridTransportador(Index))
    TxtGridTransportador(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridTransportador(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 120 Then Scroll = 120
    ScrollTransportador.Value = Scroll
    FraTransportadorNavega.Left = -ScrollTransportador.Value + 60
End Sub
Private Sub TxtGridTransportador_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 6 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridTransportador(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridTransportador(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridTransportador_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index <> 0 And Index <> 2 And TxtGridTransportador(Index) = "" Then
            TxtGridTransportador(Index).SetFocus
            Exit Sub
        End If
        If Index = 2 Then
            CmdTransportador(0).SetFocus
            Exit Sub
        Else
            If Index = 0 And TxtGridTransportador(0) <> "" Then
                MascCpo = TxtGridTransportador(Index): MascTip = "###": Mascara: TxtGridTransportador(Index) = MascRet
                On Error Resume Next
                For A = 0 To DBGridTransportador.VisibleRows - 1
                    DBGridTransportador.Row = A
                    On Error Resume Next
                    If DBGridTransportador.Columns(0) = TxtGridTransportador(0) Then
                        For B = 0 To 2
                            TxtGridTransportador(B) = DBGridTransportador.Columns(B)
                        Next B
                        SendKeys "{TAB}"
                        Exit Sub
                    End If
                    On Error GoTo 0
                Next A
            End If
            If Index = 0 And TxtGridTransportador(0) = "" Then
                Botao_Gravar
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
Private Sub TxtGridTransportador_LostFocus(Index As Integer)
    TxtGridTransportador(Index).BackColor = &H80000005
    MensStatusBar ""
    If TxtGridTransportador(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridTransportador(A) = ""
        Next A
        On Error Resume Next
        TxtUsuarioTransportador.SetFocus
        Exit Sub
    End If
    If Len(TxtGridTransportador(Index)) <> 0 Then
        MascTip = ""
        If Index = 0 Then MascTip = "###"                  'Transportador
        If MascTip <> "" Then
            MascCpo = TxtGridTransportador(Index): Mascara: TxtGridTransportador(Index) = MascRet
        End If
        If Index = 0 Then
            MascCpo = TxtGridTransportador(Index): Mascara: TxtGridTransportador(Index) = MascRet
        End If
        If Index = 2 Then                                  'Placa
        If Not (Mid(TxtGridTransportador(Index), 4, 1) = " " Or Mid(TxtGridTransportador(Index), 4, 1) = "-") Then
            MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
            TxtGridTransportador(Index).SetFocus
            Exit Sub
        End If
        For A = 1 To 3
            If Mid(TxtGridTransportador(Index), A, 1) < "A" Or Mid(TxtGridTransportador(Index), A, 1) > "Z" Then
                MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
                TxtGridTransportador(Index).SetFocus
                Exit Sub
            End If
        Next A
        For A = 5 To 8
            If Mid(TxtGridTransportador(Index), A, 1) < "0" Or Mid(TxtGridTransportador(Index), A, 1) > "9" Then
                MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
                TxtGridTransportador(Index).SetFocus
                Exit Sub
            End If
        Next A
    End If
End If
End Sub
Private Sub Vincular()
    Desativa_Botao
    Msg = MsgBox("Deseja vincular agora todos os Transportadores de Pedidos ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = " SELECT Transportador FROM VendaPedido WHERE Transportador NOT IN (SELECT Chave FROM VendaTransportador)" + Chr(13)
        SQL = SQL + " GROUP BY Transportador" + Chr(13)
        SQL = SQL + " ORDER BY Transportador"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        While Not (TblCons.EOF)
            SQL = "INSERT INTO VendaTransportador (" + Chr(13)
            SQL = SQL + "Codigo" + ", " + Chr(13)
            SQL = SQL + "Transportador" + ", " + Chr(13)
            SQL = SQL + "Motorista" + ", " + Chr(13)
            SQL = SQL + "Placa" + ", " + Chr(13)
            SQL = SQL + "Chave " + ") " + Chr(13)
            SQL = SQL + "VALUES ( " + Chr(13)
            SQL = SQL + AspTip + Left(TblCons("Transportador"), 7) + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + "000" + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + "O PROPRIO" + AspTip + ", " + Chr(13)
            SQL = SQL + MSqlStr("") + ", " + Chr(13)
            SQL = SQL + AspTip + TblCons("Transportador") + AspTip + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
        Wend
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
    End If
    Ativa_Botao
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    Set TblFornecedor = Nothing
    Set TblFornecedorAux = Nothing
End Sub
