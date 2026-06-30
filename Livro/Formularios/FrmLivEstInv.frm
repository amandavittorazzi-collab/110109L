VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUPROGRESS.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmLivEstInv 
   Caption         =   "Cadastro de Inventários Fiscais"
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
   Icon            =   "FrmLivEstInv.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   60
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
            Key             =   "CmdGems"
            Object.ToolTipText     =   "Gerar Gems de Inventário"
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
   Begin VB.Frame Frame1 
      Height          =   6100
      Left            =   60
      TabIndex        =   0
      Top             =   250
      Width           =   11355
      Begin VB.TextBox TxtCtaContabil 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7440
         MaxLength       =   20
         TabIndex        =   14
         Top             =   550
         Width           =   2475
      End
      Begin VB.TextBox TxtAliquota 
         Alignment       =   1  'Right Justify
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
         Left            =   5160
         MaxLength       =   16
         TabIndex        =   12
         ToolTipText     =   "Percentual de Aliquota para Calculo do Debito de Icms"
         Top             =   550
         Width           =   900
      End
      Begin VB.TextBox TxtSped 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   250
         Left            =   1150
         Locked          =   -1  'True
         MaxLength       =   1
         TabIndex        =   8
         ToolTipText     =   "Marcar para enviar para Sped"
         Top             =   550
         Width           =   270
      End
      Begin VB.TextBox TxtSpedMMAA 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3330
         MaxLength       =   4
         TabIndex        =   10
         Top             =   550
         Width           =   690
      End
      Begin VB.TextBox TxtInvMesTp 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4980
         MaxLength       =   1
         TabIndex        =   6
         ToolTipText     =   "1-Final 2-Mudança Tributação 3-Produção 4-Produção Retificadora 5-Det Fisco 6-Ctrl Merc St 8-Complemento ST  9-FCP(C-CAT 42)"
         Top             =   200
         Width           =   270
      End
      Begin VB.TextBox TxtGemsOK 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   250
         Left            =   10980
         Locked          =   -1  'True
         MaxLength       =   1
         TabIndex        =   18
         Top             =   550
         Width           =   270
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   150
         Top             =   4440
         Visible         =   0   'False
         Width           =   9780
         _ExtentX        =   17251
         _ExtentY        =   503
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
         Picture         =   "FrmLivEstInv.frx":06EA
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Frame FraItemPrincipal 
         Caption         =   "FraItemPrincipal"
         Height          =   3105
         Left            =   400
         TabIndex        =   19
         Top             =   1170
         Width           =   10500
         Begin VB.Frame FraItem 
            Caption         =   "FraItem"
            Height          =   2800
            Left            =   100
            TabIndex        =   20
            Top             =   150
            Width           =   10300
            Begin Threed.SSCheck ChkBuscar 
               Height          =   225
               Left            =   30
               TabIndex        =   64
               ToolTipText     =   "Buscar quantidade e valor do Estoque Fiscal n Digitação"
               Top             =   2340
               Width           =   825
               _Version        =   65536
               _ExtentX        =   1455
               _ExtentY        =   397
               _StockProps     =   78
               Caption         =   "Buscar"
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
            Begin VB.HScrollBar ScrollItem 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               SmallChange     =   600
               TabIndex        =   21
               Top             =   2340
               Width           =   7400
            End
            Begin VB.Frame FraItemBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   40
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   41
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivEstInv.frx":0706
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   42
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivEstInv.frx":0A20
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   43
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivEstInv.frx":0B7A
               End
            End
            Begin VB.Frame FraItemBase 
               Caption         =   "FraItemBase"
               Height          =   2100
               Left            =   680
               TabIndex        =   22
               Top             =   120
               Width           =   9500
               Begin VB.Frame FraItemNavega 
                  Caption         =   "FraItemNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   23
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridItem 
                     Bindings        =   "FrmLivEstInv.frx":1114
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   24
                     Top             =   250
                     Width           =   16000
                     _ExtentX        =   28231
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
                     ColumnCount     =   14
                     BeginProperty Column00 
                        DataField       =   "Produto"
                        Caption         =   "Produto"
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
                     BeginProperty Column03 
                        DataField       =   "Unitario"
                        Caption         =   "Unitario"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column04 
                        DataField       =   "Total"
                        Caption         =   "Total"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column05 
                        DataField       =   "IcmsCst"
                        Caption         =   "Cst"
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
                        DataField       =   "IcmsDeb"
                        Caption         =   "Débito"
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
                        DataField       =   "IcmsCre"
                        Caption         =   "Crédito"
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
                        DataField       =   "ImpostoRenda"
                        Caption         =   "Imp.Renda"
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
                        DataField       =   "IcmsSt"
                        Caption         =   "Icms St"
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
                     BeginProperty Column10 
                        DataField       =   "Vl_Icms_Op"
                        Caption         =   "Vl_Icms_Op"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column11 
                        DataField       =   "Vl_Bc_Icms_St"
                        Caption         =   "Vl_Bc_Icms_St"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column12 
                        DataField       =   "Vl_Icms_St"
                        Caption         =   "Vl_Icms_St"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column13 
                        DataField       =   "Vl_Fcp"
                        Caption         =   "Vl_Fcp"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000000"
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
                           ColumnWidth     =   705,26
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   3495,118
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   900,284
                        EndProperty
                        BeginProperty Column03 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column04 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column05 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   404,787
                        EndProperty
                        BeginProperty Column06 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column07 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column08 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column09 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column10 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column11 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column12 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column13 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraItemDados 
                  Caption         =   "                                                                                           FraItemDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   25
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   13
                     Left            =   4110
                     TabIndex        =   39
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   12
                     Left            =   3840
                     TabIndex        =   38
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   11
                     Left            =   3570
                     TabIndex        =   37
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   10
                     Left            =   3270
                     TabIndex        =   36
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   9
                     Left            =   2970
                     TabIndex        =   35
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   8
                     Left            =   2670
                     TabIndex        =   34
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   7
                     Left            =   2370
                     TabIndex        =   33
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   6
                     Left            =   2085
                     TabIndex        =   32
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   5
                     Left            =   1800
                     TabIndex        =   31
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   4
                     Left            =   1500
                     TabIndex        =   30
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   3
                     Left            =   1215
                     Locked          =   -1  'True
                     TabIndex        =   29
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   2
                     Left            =   930
                     TabIndex        =   28
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   1
                     Left            =   645
                     Locked          =   -1  'True
                     TabIndex        =   27
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   315
                     Index           =   0
                     Left            =   360
                     TabIndex        =   26
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdItemFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstInv.frx":112C
               Style           =   1  'Graphical
               TabIndex        =   44
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstInv.frx":19F6
               Style           =   1  'Graphical
               TabIndex        =   45
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstInv.frx":22C0
               Style           =   1  'Graphical
               TabIndex        =   46
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstInv.frx":2B8A
               Style           =   1  'Graphical
               TabIndex        =   47
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdItemScroll 
               Height          =   1335
               Left            =   450
               TabIndex        =   48
               Top             =   420
               Width           =   285
               _ExtentX        =   503
               _ExtentY        =   2355
               _Version        =   393216
               OLEDropMode     =   1
               Orientation     =   1
               TickStyle       =   3
            End
            Begin Threed.SSCommand CmdAjustarQtd 
               Height          =   315
               Left            =   120
               TabIndex        =   65
               ToolTipText     =   "Ajustar Quantidade Base LivEstMovimento"
               Top             =   1770
               Width           =   315
               _Version        =   65536
               _ExtentX        =   556
               _ExtentY        =   556
               _StockProps     =   78
               BevelWidth      =   0
               AutoSize        =   1
               Picture         =   "FrmLivEstInv.frx":3454
            End
         End
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1150
         MaxLength       =   8
         TabIndex        =   2
         Top             =   200
         Width           =   960
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6270
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   50
         Top             =   200
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2760
         MaxLength       =   10
         TabIndex        =   4
         ToolTipText     =   "Data do Estoque Final"
         Top             =   200
         Width           =   1200
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   315
         Left            =   1150
         MaxLength       =   100
         TabIndex        =   16
         Top             =   900
         Width           =   10110
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   52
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
         TabIndex        =   53
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEstInv.frx":3B4E
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   54
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEstInv.frx":42A0
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   55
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
         TabIndex        =   56
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEstInv.frx":49F2
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   57
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivEstInv.frx":5144
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5535
         TabIndex        =   58
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptData 
         Caption         =   "Data"
         Height          =   195
         Left            =   7360
         TabIndex        =   59
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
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
         Left            =   30
         Top             =   5400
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
               Picture         =   "FrmLivEstInv.frx":5896
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":5BB2
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":5ECE
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":61EA
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":6AC6
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":6DE2
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":7236
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":768A
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":79A6
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstInv.frx":7CC0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   61
         ToolTipText     =   "Efetivar"
         Top             =   4450
         Visible         =   0   'False
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivEstInv.frx":859A
      End
      Begin Threed.SSCommand CmdImportar 
         Height          =   540
         Left            =   10110
         TabIndex        =   63
         ToolTipText     =   "Importar da Movimentação de Estoques"
         Top             =   4470
         Visible         =   0   'False
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivEstInv.frx":8E74
      End
      Begin MSComDlg.CommonDialog CdlAbrir 
         Left            =   510
         Top             =   5520
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         DefaultExt      =   "Txt"
         FontName        =   "Arial"
         FromPage        =   1
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Conta :"
         Height          =   210
         Left            =   6810
         TabIndex        =   13
         Top             =   550
         Width           =   510
      End
      Begin VB.Label LblMensagem 
         Alignment       =   2  'Center
         Caption         =   "Para incluir um inventário : Gere um registro na Inclusão e chame a importação pela Alteração do registro incluído"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C000C0&
         Height          =   255
         Left            =   210
         TabIndex        =   66
         Top             =   5750
         Width           =   11115
      End
      Begin VB.Label LblAliquota 
         AutoSize        =   -1  'True
         Caption         =   "Aliquota :"
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4440
         TabIndex        =   11
         Top             =   550
         Visible         =   0   'False
         Width           =   660
      End
      Begin VB.Label LblSPed 
         AutoSize        =   -1  'True
         Caption         =   "&Enviar Sped:"
         Height          =   210
         Left            =   120
         TabIndex        =   7
         Top             =   550
         Width           =   915
      End
      Begin VB.Label LblSpedMMAA 
         AutoSize        =   -1  'True
         Caption         =   "&Mês Ano :"
         Height          =   210
         Left            =   2460
         TabIndex        =   9
         Top             =   550
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo :"
         Height          =   210
         Left            =   4350
         TabIndex        =   5
         Top             =   200
         Width           =   390
      End
      Begin VB.Label LblEstoqueOk 
         AutoSize        =   -1  'True
         Caption         =   "Gems OK:"
         Height          =   210
         Left            =   10110
         TabIndex        =   17
         Top             =   550
         Width           =   735
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   120
         TabIndex        =   1
         Top             =   200
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   5520
         TabIndex        =   49
         Top             =   200
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   6705
         TabIndex        =   51
         Top             =   195
         Width           =   4545
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   2280
         TabIndex        =   3
         Top             =   200
         Width           =   420
      End
      Begin VB.Label LblObservação 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   210
         Left            =   120
         TabIndex        =   15
         Top             =   900
         Width           =   990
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
         TabIndex        =   62
         Top             =   4770
         Width           =   9780
      End
   End
End
Attribute VB_Name = "FrmLivEstInv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivEstInv As Recordset
Dim TblLivEstInvAux As Recordset
Dim Registro As String
Dim TabelaCriada As String
Dim MudaSpedOk As Boolean
'*********************************************************************************************************************************
'************************************************** ITEM *************************************************************************
'*********************************************************************************************************************************
Dim ColunaItemSel As String
Dim WithEvents TblGridLivEstInvItem As Recordset
Attribute TblGridLivEstInvItem.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivEstInvItemTmp"
    IndiceTmp = "Registro,Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    Set TblGridLivEstInvItem = New Recordset
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
    If Transfer = UCase("LivEstLote_GeraInventario") Then
       GeraInventario
    End If
    If Transfer = UCase("LivEstLote_GeraGemsInventario") Then
       GeraGemsInventario
    End If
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
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    If IntegracaoTerceiros = False Then
        TlbOpcoes.Buttons(9).Visible = False
        TlbOpcoes.Buttons(10).Visible = False
    End If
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
    OptData.Visible = False
    OptRegistro.Value = False
    OptData.Value = False
    Limpa_Campos
    Desativa_Campos
    CmdImportar.Visible = False
    CmdOkEfetivar.Visible = False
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
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtObservacao.Enabled = True
    TxtInvMesTp.Enabled = True
    TxtAliquota.Enabled = True
    TxtSped.Enabled = True
    TxtSpedMMAA.Enabled = True
    TxtCtaContabil.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtObservacao.Enabled = False
    TxtInvMesTp.Enabled = False
    TxtAliquota.Enabled = False
    TxtSped.Enabled = False
    TxtSpedMMAA.Enabled = False
    TxtCtaContabil.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivEstInv.EOF Or TblLivEstInv.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivEstInv WHERE Registro = " + MSqlStr(TblLivEstInv("Registro"))
    Set TblLivEstInvAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivEstInvAux("Registro"))) Then TxtRegistro = Trim(TblLivEstInvAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivEstInvAux("Empresa"))) Then TxtEmpresa = Trim(TblLivEstInvAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivEstInvAux("Data"))) Then TxtData = Trim(TblLivEstInvAux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivEstInvAux("Observacao"))) Then TxtObservacao = Trim(TblLivEstInvAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblLivEstInvAux("InvMesTp"))) Then TxtInvMesTp = Trim(TblLivEstInvAux("InvMesTp")) Else TxtInvMesTp = ""
    If Not (IsNull(TblLivEstInvAux("Aliquota"))) Then TxtAliquota = MFormat(TblLivEstInvAux("Aliquota"), "9#,##") Else TxtAliquota = ""
    If Not (IsNull(TblLivEstInvAux("GemsOk"))) Then TxtGemsOk = Trim(TblLivEstInvAux("GemsOk")) Else TxtGemsOk = ""
    If Not (IsNull(TblLivEstInvAux("Sped"))) Then TxtSped = Trim(TblLivEstInvAux("Sped")) Else TxtSped = ""
    If Not (IsNull(TblLivEstInvAux("SpedMMAA"))) Then TxtSpedMMAA = Trim(TblLivEstInvAux("SpedMMAA")) Else TxtSpedMMAA = ""
    If Not (IsNull(TblLivEstInvAux("CtaContabil"))) Then TxtCtaContabil = Trim(TblLivEstInvAux("CtaContabil")) Else TxtCtaContabil = ""
    DescricaoEmpresa
    Registro = TxtRegistro
    DispLblNavegacao
    '****************************************************************************************************************************
    MudaSpedOk = False
    '****************************************************************************************************************************
    If TxtInvMesTp = "2" Then
       LblAliquota.Visible = True
       TxtAliquota.Visible = True
       DoEvents
    Else
       LblAliquota.Visible = False
       TxtAliquota.Visible = False
       DoEvents
    End If
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayItem
    If TxtGemsOk = "X" And Opcao = "G" Then Gravar.Enabled = False
    If TxtGemsOk <> "X" And Opcao = "G" Then Gravar.Enabled = True
    If Opcao = "A" Then CmdImportar.Visible = True

End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivEstInvItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivEstInvItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivEstInvItem " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE LivEstInvItemTmp SET" + Chr(13)
    SQL = SQL + " Unitario = ROUND(Total / Quantidade ,6)" + Chr(13)
    SQL = SQL + " WHERE  Quantidade <> 0" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtData
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    Botao_Gravar
    For A = 0 To 13
        TxtGridItem(A) = ""
    Next A
End Sub
Private Sub CmdAjustarQtd_Click()
    If TxtRegistro = "" Then Exit Sub
    If Opcao <> "A" Then Exit Sub
    Msg = MsgBox("DESEJA AJUSTAR O INVENTÁRIO BASE LIVESTMOVIMENTO ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbNo Then
       Exit Sub
    End If
    '********************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM LivEstInvItemTmp" + Chr(13)
    '********************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '********************************************************************************************************************
    Set TblConsInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsInv.EOF) Then
       TblConsInv.MoveFirst
       While Not (TblConsInv.EOF)
            '************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '************************************************************************************************************
            Produto = TblConsInv("Produto")
            Quantidade = TblConsInv("Quantidade")
            If Quantidade <> 0 Then
               IcmsDeb = MVal(TblConsInv("IcmsDeb")) / Quantidade
               IcmsCre = MVal(TblConsInv("IcmsCre")) / Quantidade
            Else
               IcmsDeb = 0
               IcmsCre = 0
            End If
            '************************************************************************************************************
            Call VerEstoque("LivEstMovimento", TxtEmpresa, Produto, TxtData, "Final")
            '************************************************************************************************************
            SQL = " UPDATE LivEstInvItemTmp SET" + Chr(13)
            SQL = SQL + " Quantidade = " + MSqlNum(EstoqueFimQtd) + ", " + Chr(13)
            SQL = SQL + " Unitario = " + MSqlNum(EstoqueFimUni) + ", " + Chr(13)
            SQL = SQL + " Total = " + MSqlNum(EstoqueFimVlr) + ", " + Chr(13)
            SQL = SQL + " IcmsDeb = " + MSqlNum(EstoqueFimQtd * IcmsDeb) + ", " + Chr(13)
            SQL = SQL + " IcmsCre = " + MSqlNum(EstoqueFimQtd * IcmsCre) + Chr(13)
            SQL = SQL + " WHERE Produto = " + MSqlStr(Produto)
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************
            TblConsInv.MoveNext
       Wend
    End If
    Set TblConsInv = Nothing
    '********************************************************************************************************************
    Termometro.Visible = False
    '********************************************************************************************************************
    DisplayItem
    '********************************************************************************************************************
    Gravar_Tabela
    '********************************************************************************************************************
    Me.Show: DoEvents
    '************************************************************************************************************************
    Screen.MousePointer = 0
    '************************************************************************************************************************
    TxtRegistro.SetFocus
    '************************************************************************************************************************
End Sub
Private Sub CmdImportar_Click()
    If TxtRegistro = "" And TlbOpcoes.Buttons(3).Enabled = True Then
        MsgBox "Selecione um Registro ...", vbExclamation, "Atenção !!!"
        Desativa_Botao
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
     SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
     Set TblCons = AbreTabela.SqlSELECT(SQL)
     '****************************************************************************************************************************
     If MNull(TblCons("GerarEstoqueFiscal")) = "" Then
        GerarEstoqueFiscal = False
     Else
        GerarEstoqueFiscal = True
     End If
     Set TblCons = Nothing
    '************************************************************************************************************************
    Msg = MsgBox("DESEJA IMPORTAR O INVENTÁRIO" + Chr(13) + "SOBREPONDO A EXISTENTE ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If TxtInvMesTp = "" Then
            MsgBox "SELECIONE TIPO DE INVENTÁRIO ...", vbExclamation, "Atenção"
            Me.Show: DoEvents
            TxtInvMesTp.SetFocus
            Exit Sub
        End If
        '****************************************************************************************************************************
        RegTxt = TxtRegistro
        Gravar_Tabela
        TxtRegistro = RegTxt
        SQL = "SELECT Registro FROM LivEstInv WHERE Registro = " + MSqlStr(TxtRegistro)
        Ler_Tabela
        Opcao = "A"
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        '****************************************************************************************************************************
        If GerarEstoqueFiscal = False And (TxtInvMesTp = "1" Or TxtInvMesTp = "5" Or TxtInvMesTp = "8") Then
           Inventario_Superus
        End If
        '****************************************************************************************************************************
        If GerarEstoqueFiscal = True And TxtInvMesTp = "1" Then
           Inventario_LivEstMovimento
        End If
        '****************************************************************************************************************************
        If TxtInvMesTp = "2" Or TxtInvMesTp = "9" Or TxtInvMesTp = "3" Or TxtInvMesTp = "4" Or TxtInvMesTp = "6" Or TxtInvMesTp = "C" Then
           Inventario_Superus
        End If
        '************************************************************************************************************************
        If TxtInvMesTp = "2" And MVal(TxtAliquota) <> 0 Then
            '********************************************************************************************************************
            SQL = "UPDATE LivEstInvItemTmp SET IcmsDeb = ROUND(Total * " + MSqlNum(TxtAliquota) + " / 100 ,2),IcmsCre=0"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        DisplayItem
        '************************************************************************************************************************
        Gravar_Tabela
        '************************************************************************************************************************
    End If
    '************************************************************************************************************************
    Me.Show: DoEvents
    '************************************************************************************************************************
    Screen.MousePointer = 0
    '************************************************************************************************************************
    TxtRegistro.SetFocus
    '************************************************************************************************************************
End Sub
Private Sub Inventario_LivEstMovimento()
        '************************************************************************************************************************
        SQL = "DELETE LivEstInvItemTmp"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO LivEstInvItemTmp" + Chr(13)
        SQL = SQL + " SELECT " + MSqlStr(TxtRegistro) + ",Produto,Final,FinalCm,FinalTotal,'',0,0" + Chr(13)
        SQL = SQL + " FROM  LivEstMovimento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + " AND  (Empresa,Data,Produto,Registro) IN (SELECT Empresa,MAX(Data),Produto,MAX(Registro)" + Chr(13)
        SQL = SQL + "                                          FROM LivEstMovimento" + Chr(13)
        SQL = SQL + "                                          WHERE Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
        SQL = SQL + "                                          AND Data <= " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + "                                          AND Produto NOT IN (SELECT Produto FROM CadProdutoAgruparitem)" + Chr(13)
        SQL = SQL + "            AND   (Empresa,Produto) NOT IN (SELECT Empresa,Codigo From LivEstMixFiscal" + Chr(13)
        SQL = SQL + "                                            WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                           )" + Chr(13)
        SQL = SQL + "                                          GROUP BY Empresa,Produto" + Chr(13)
        SQL = SQL + "                                         )" + Chr(13)
        SQL = SQL + " AND   Final >0" + Chr(13)
        SQL = SQL + " AND   FinalTotal >0" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Inventario_Superus()
        '************************************************************************************************************************
        If TxtInvMesTp = "6" Then
            '********************************************************************************************************************
            SQL = "SELECT Loja FROM VinculoEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            Loja = TblCons("Loja")
            Set TblCons = Nothing
        End If
        '****************************************************************************************************************************
        SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        If MNull(TblCons("GerarEstoqueFiscal")) = "" Then
           GerarEstoqueFiscal = False
        Else
           GerarEstoqueFiscal = True
        End If
        '****************************************************************************************************************************
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Dim Unitario As Double
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "DELETE LivEstInvItemTmp"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "  SELECT P.Codigo AS Codigo," + Chr(13)
        If TxtInvMesTp <> "6" Then
            SQL = SQL + "         SUM(V.Quantidade) AS Quantidade," + Chr(13)
            SQL = SQL + "         SUM(V.Total) AS Total," + Chr(13)
        Else
            SQL = SQL + "         SUM(V.Quant) AS Quantidade," + Chr(13)
            SQL = SQL + "         SUM(V.Quant * V.CustoBruto) AS Total," + Chr(13)
        End If
        If EmpresaUF <> "RS" And (TxtInvMesTp = "1" Or TxtInvMesTp = "3" Or TxtInvMesTp = "4" Or TxtInvMesTp = "5" Or TxtInvMesTp = "8" Or TxtInvMesTp = "C") Then
            SQL = SQL + "         V.CstCredito AS Cst," + Chr(13)
            SQL = SQL + "         0 AS Debito," + Chr(13)
            SQL = SQL + "         0 AS Credito," + Chr(13)
            SQL = SQL + "         SUM(V.ValorLiquido * V.Quantidade) AS ImpostoRenda" + Chr(13)
        End If
        If EmpresaUF = "RS" And (TxtInvMesTp = "1" Or TxtInvMesTp = "3" Or TxtInvMesTp = "4" Or TxtInvMesTp = "5" Or TxtInvMesTp = "8" Or TxtInvMesTp = "C") Then
            SQL = SQL + "         DECODE(AliquotaDebito,0,V.CstCredito,V.CstDebito) AS Cst," + Chr(13)
            SQL = SQL + "         SUM(V.Total * V.AliquotaDebito /100) AS Debito," + Chr(13)
            SQL = SQL + "         SUM(V.Total * V.AliquotaCredito /100) AS Credito," + Chr(13)
            SQL = SQL + "         SUM(V.ValorLiquido * V.Quantidade) AS ImpostoRenda" + Chr(13)
        End If
        If TxtInvMesTp = "2" Then
            SQL = SQL + "         DECODE(AliquotaDebito,0,V.CstCredito,V.CstDebito) AS Cst," + Chr(13)
            SQL = SQL + "         SUM(V.Total * V.AliquotaDebito /100) AS Debito," + Chr(13)
            SQL = SQL + "         SUM(V.Total * V.AliquotaCredito /100) AS Credito," + Chr(13)
            SQL = SQL + "         0 AS ImpostoRenda" + Chr(13)
        End If
        If TxtInvMesTp = "6" Then
            SQL = SQL + "        SUM(Vl_Icms_Op)    AS Vl_Icms_Op    , " + Chr(13)
            SQL = SQL + "        SUM(Vl_Bc_Icms_St) AS Vl_Bc_Icms_St , " + Chr(13)
            SQL = SQL + "        SUM(Vl_Icms_St)    AS Vl_Icms_St    , " + Chr(13)
            SQL = SQL + "        SUM(Vl_Fcp)        AS Vl_Fcp          " + Chr(13)
        End If
        If TxtInvMesTp = "9" Then
            SQL = SQL + "         V.CstCredito AS Cst," + Chr(13)
            SQL = SQL + "         CASE WHEN P.Dip BETWEEN '24000000' AND '24999999' THEN"
            SQL = SQL + "                   SUM(ROUND(V.Total * .07,2))" + Chr(13)
            SQL = SQL + "              ELSE" + Chr(13)
            SQL = SQL + "                   SUM(ROUND(V.Total * .04,2))" + Chr(13)
            SQL = SQL + "              END  AS Debito," + Chr(13)
            SQL = SQL + "         SUM(ROUND(V.Total * .02,2)) AS Credito" + Chr(13)
        End If
        If TxtInvMesTp = "C" Then
            SQL = SQL + "         V.CstCredito AS Cst," + Chr(13)
            SQL = SQL + "       , SUM(V.IcmsSt) AS IcmsSt" + Chr(13)
        End If
        If TxtInvMesTp = "6" Then
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".Sl_Ajuste_St_H030" + Link + " V," + Chr(13)
            SQL = SQL + "          CadProduto P" + Chr(13)
            SQL = SQL + " WHERE V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
            SQL = SQL + " AND   INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
            SQL = SQL + " AND   V.Loja = " + MSqlNum(Loja) + Chr(13)
            SQL = SQL + " AND   V.Data =  " + MSqlDat(TxtData) + Chr(13)
            SQL = SQL + " GROUP BY P.Codigo"
        Else
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_Inventario" + Link + " V," + Chr(13)
            SQL = SQL + "          CadProduto P" + Chr(13)
            SQL = SQL + " WHERE V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
            SQL = SQL + " AND   INSTR(P.Referencia , 'FISCAL') = 0" + Chr(13)
            SQL = SQL + " AND   V.Empresa = " + MSqlNum(Vinculo_EmpresaLinnerSuperus(TxtEmpresa)) + Chr(13)
            If TxtInvMesTp = "C" Then
                SQL = SQL + " AND   V.IcmsSt <> 0" + Chr(13)
            End If
            If TxtInvMesTp <> "C" Then
               If TxtInvMesTp = "3" Or TxtInvMesTp = "4" Then
                  If TxtInvMesTp = "3" Then SQL = SQL + " AND   V.MotivoContabil = " + MSqlNum("10") + Chr(13)
                  If TxtInvMesTp = "4" Then SQL = SQL + " AND   V.MotivoContabil = " + MSqlNum("11") + Chr(13)
               Else
                  SQL = SQL + " AND   V.MotivoContabil = " + MSqlNum(TxtInvMesTp) + Chr(13)
               End If
            End If
            SQL = SQL + " AND   V.Data =  " + MSqlDat(TxtData) + Chr(13)
            SQL = SQL + " GROUP BY P.Codigo,P.Dip,"
            If EmpresaUF <> "RS" And (TxtInvMesTp = "1" Or TxtInvMesTp = "3" Or TxtInvMesTp = "4" Or TxtInvMesTp = "5" Or TxtInvMesTp = "8" Or TxtInvMesTp = "C") Then
               SQL = SQL + "V.CstCredito " + Chr(13)
            End If
            If EmpresaUF = "RS" And (TxtInvMesTp = "1" Or TxtInvMesTp = "3" Or TxtInvMesTp = "4" Or TxtInvMesTp = "5" Or TxtInvMesTp = "8" Or TxtInvMesTp = "C") Then
                SQL = SQL + "  V.CstCredito,v.AliquotaDebito,V.CstDebito" + Chr(13)
            End If
            If TxtInvMesTp = "2" Then
               SQL = SQL + "DECODE(V.AliquotaDebito,0,V.CstCredito,V.CstDebito)" + Chr(13)
            End If
        End If
        '************************************************************************************************************************
        Termometro.Min = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Value = 0
        Termometro.Visible = True
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Termometro.Value = Termometro.Value + 1: DoEvents
                Empresa = TxtEmpresa
                Codigo = TblCons("Codigo")
                SQL = " SELECT * FROM LivEstMixFiscal" + Chr(13)
                SQL = SQL + " WHERE  Empresa = " + MSqlStr(Empresa) + Chr(13)
                SQL = SQL + " AND    Codigo = " + MSqlStr(Codigo)
                Set TblConsMix = AbreTabela.SqlSELECT(SQL)
                If TblConsMix.EOF Or GerarEstoqueFiscal = False Then
                    Quantidade = MVal(TblCons("Quantidade"))
                    Total = MVal(TblCons("Total"))
                    If Quantidade <> 0 Then
                       Unitario = Round(Total / Quantidade, 6)
                    Else
                       Unitario = 0
                    End If
                    If TxtInvMesTp = "6" Then
                        VL_ICMS_OP = MVal(TblCons("Vl_Icms_Op"))
                        VL_BC_ICMS_ST = MVal(TblCons("Vl_Bc_Icms_St"))
                        VL_ICMS_ST = MVal(TblCons("Vl_Icms_St"))
                        VL_FCP = MVal(TblCons("Vl_Fcp"))
                        '********************************************************************************************************************
                        ImpostoRenda = 0
                        Cst = "000"
                        Debito = 0
                        Credito = 0
                        IcmsSt = 0
                        '********************************************************************************************************************
                    Else
                        VL_ICMS_OP = 0
                        VL_BC_ICMS_ST = 0
                        VL_ICMS_ST = 0
                        VL_FCP = 0
                        '********************************************************************************************************************
                        ImpostoRenda = MVal(TblCons("ImpostoRenda"))
                        Cst = TblCons("Cst")
                        Debito = TblCons("Debito")
                        Credito = TblCons("Credito")
                        If TxtInvMesTp = "C" Then
                           IcmsSt = TblCons("IcmsSt")
                        Else
                           IcmsSt = 0
                        End If
                        '********************************************************************************************************************
                    End If
                    '************************************************************************************************************************
                    SQL = " INSERT INTO LivEstInvItemTmp (Registro,Produto,Quantidade,Unitario,Total,IcmsCst,IcmsDeb,IcmsCre,ImpostoRenda,IcmsSt,Vl_Icms_Op,Vl_Bc_Icms_St,Vl_Icms_St,Vl_Fcp)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)
                    SQL = SQL + MSqlNum(Quantidade) + "," + Chr(13)
                    SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)
                    SQL = SQL + MSqlNum(Total) + "," + Chr(13)
                    If EmpresaUF <> "RS" Then
                        If TxtInvMesTp = "1" Or TxtInvMesTp = "3" Or TxtInvMesTp = "4" Or TxtInvMesTp = "5" Or TxtInvMesTp = "8" Then
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlNum(0) + "," + Chr(13)
                            SQL = SQL + MSqlNum(0) + "," + Chr(13)
                            SQL = SQL + MSqlNum(ImpostoRenda) + "," + Chr(13)
                            SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        End If
                    Else
                        If TxtInvMesTp = "1" Or TxtInvMesTp = "3" Or TxtInvMesTp = "4" Or TxtInvMesTp = "5" Or TxtInvMesTp = "8" Then
                            SQL = SQL + MSqlStr("") + "," + Chr(13)
                            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)
                            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)
                            SQL = SQL + MSqlNum(ImpostoRenda) + "," + Chr(13)
                            SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        End If
                    End If
                    If TxtInvMesTp = "2" Then
                        SQL = SQL + MSqlStr(Cst) + "," + Chr(13)
                        SQL = SQL + MSqlNum(Debito) + "," + Chr(13)
                        SQL = SQL + MSqlNum(Credito) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                    End If
                    If TxtInvMesTp = "9" Then
                        SQL = SQL + MSqlStr("060") + "," + Chr(13)
                        SQL = SQL + MSqlNum(Debito) + "," + Chr(13)
                        SQL = SQL + MSqlNum(Credito) + ")" + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                    End If
                    If TxtInvMesTp = "C" Then
                        SQL = SQL + MSqlStr("") + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(IcmsSt) + "," + Chr(13)
                    End If
                    '**********************************************************************************************************
                    '************************** H030 - FCP ********************************************************************
                    '**********************************************************************************************************
                    If TxtInvMesTp = "6" Then
                        SQL = SQL + MSqlStr("") + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                        SQL = SQL + MSqlNum(0) + "," + Chr(13)
                    End If
                    SQL = SQL + MSqlNum(VL_ICMS_OP) + "," + Chr(13)
                    SQL = SQL + MSqlNum(VL_BC_ICMS_ST) + "," + Chr(13)
                    SQL = SQL + MSqlNum(VL_ICMS_ST) + "," + Chr(13)
                    SQL = SQL + MSqlNum(VL_FCP) + ")" + Chr(13)
                    '**********************************************************************************************************
                    AbreTabela.SqlSELECT (SQL)
                    '**********************************************************************************************************
                End If
                Set TblConsMix = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        Termometro.Visible = False
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        DisplayItem
        '************************************************************************************************************************
        Gravar_Tabela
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A100"
    NCpo = NCpo + 1: Cpo(NCpo) = "InvMesTp": CpoTxt(NCpo) = TxtInvMesTp: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Aliquota": CpoTxt(NCpo) = TxtAliquota: CpoMas(NCpo) = "9#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped": CpoTxt(NCpo) = TxtSped: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "SpedMMAA": CpoTxt(NCpo) = TxtSpedMMAA: CpoMas(NCpo) = "A4"
    NCpo = NCpo + 1: Cpo(NCpo) = "CtaContabil": CpoTxt(NCpo) = TxtCtaContabil: CpoMas(NCpo) = "A30"
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivEstInvItem WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivEstInv WHERE Registro=" + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Max(Registro) FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRegistro = 0
        If Not (TblCons.EOF) Then MaxRegistro = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM LivEstInv WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtRegistro) < Val(MaxRegistro) Then TxtRegistro = MaxRegistro
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            TxtRegistro = PFormat(TxtRegistro, "########")
            CpoTxt(1) = TxtRegistro
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO LivEstInv(" + Chr(13)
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
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        If Mult = True Then
            '********************************************************************************************************************
            '************************************* ITEM *************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivEstInvItemTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivEstInvItem "
        SQL = SQL + " SELECT * FROM LivEstInvItemTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivEstInv SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = "DELETE LivEstInvItem WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO LivEstInvItem "
        SQL = SQL + " SELECT * FROM LivEstInvItemTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        '************************************************************************************************************************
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
    '*********************************************************************************************************************************
    Arquivo.CommitTrans
    '*********************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtObservacao = ""
    TxtInvMesTp = ""
    TxtAliquota = ""
    LblAliquota.Visible = False
    TxtAliquota.Visible = False
    TxtGemsOk = ""
    TxtSped = ""
    TxtSpedMMAA = ""
    TxtCtaContabil = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    ScrollItem = 0
    For A = 0 To 13
        TxtGridItem(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivEstInvItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivEstInvItem.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivEstInvItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivEstInvItem
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 13
        TxtGridItem(A).Alignment = DBGridItem.Columns(A).Alignment
        TxtGridItem(A).Top = 0
        TxtGridItem(A).Left = PosL
        TxtGridItem(A).Width = DBGridItem.Columns(A).Width
        ScrollItem.Max = ScrollItem.Max + DBGridItem.Columns(A).Width
        PosL = PosL + DBGridItem.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraItemPrincipal.Caption = ""
    FraItem.Caption = ""
    FraItemBase.Caption = ""
    FraItemNavega.Caption = ""
    FraItemDados.Caption = ""
    FraItemBase.BorderStyle = 0
    FraItemNavega.BorderStyle = 0
    FraItemDados.BorderStyle = 0
    FraItemBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridItem.Left = 100
    DBGridItem.Top = 50
    DBGridItem.Height = 1420
    DBGridItem.Width = PosL
    '****************************************************************************************************************************
    FraItem.Left = 100
    FraItem.Top = 150
    FraItem.Height = 2800
    FraItem.Width = 10300
    '****************************************************************************************************************************
    FraItemBase.Left = 700
    FraItemBase.Top = 120
    FraItemBase.Height = 2100
    FraItemBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraItemNavega.Left = 0
    FraItemNavega.Top = 0
    FraItemNavega.Height = 1500
    FraItemNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraItemDados.Left = 0
    FraItemDados.Top = 1500
    FraItemDados.Height = 500
    FraItemDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraItemBotao.Left = 1000
    FraItemBotao.Top = 2300
    FraItemBotao.Height = 400
    FraItemBotao.Width = 1300
    '****************************************************************************************************************************
    CmdItemFirst.Left = 100
    CmdItemFirst.Top = 500
    CmdItemFirst.Height = 300
    CmdItemFirst.Width = 300
    '****************************************************************************************************************************
    CmdItemPrevious.Left = 100
    CmdItemPrevious.Top = 800
    CmdItemPrevious.Height = 300
    CmdItemPrevious.Width = 300
    '****************************************************************************************************************************
    CmdItemNext.Left = 100
    CmdItemNext.Top = 1100
    CmdItemNext.Height = 300
    CmdItemNext.Width = 300
    '****************************************************************************************************************************
    CmdItemLast.Left = 100
    CmdItemLast.Top = 1400
    CmdItemLast.Height = 300
    CmdItemLast.Width = 300
    '****************************************************************************************************************************
    CmdItemScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollItem_Change()
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    FraItemNavega.Left = -ScrollItem.Value
    FraItemDados.Left = -ScrollItem.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 1 Then
        CmdItem_Click (0)
    End If
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtData = "" Then TxtData.SetFocus: Exit Sub
   'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
   'If TxtInvMesTp  = "" Then TxtInvMesTp.SetFocus : Exit Sub
   'If TxtAliquota  = "" Then TxtAliquota.SetFocus : Exit Sub
    If TxtInvMesTp <> "2" Then TxtAliquota = ""
    If TxtSped = "" Then TxtSpedMMAA = ""
    If TxtSped <> "" And TxtSpedMMAA = "" Then TxtSpedMMAA.SetFocus: Exit Sub
    '****************************************************************************************************************************
    If MVal(TxtSpedMMAA) = 0 Then TxtSpedMMAA = ""
    '****************************************************************************************************************************
    If MVal(TxtSpedMMAA) <> 0 Then
        TxtSpedMMAA = PFormat(TxtSpedMMAA, "####")
        If Left(TxtSpedMMAA, 2) < "01" Or Left(TxtSpedMMAA, 2) > "12" Then TxtSpedMMAA.SetFocus: Exit Sub
        If Right(TxtSpedMMAA, 2) < Right(TxtData, 2) Then TxtSpedMMAA.SetFocus: Exit Sub
        If Right(TxtSpedMMAA, 2) > PFormat(Right(TxtData, 2) + 1, "##") Then TxtSpedMMAA.SetFocus: Exit Sub
        '************************************************************************************************************************
        If TxtInvMesTp = "4" And CDate(TxtData) >= MDataPri(TxtSpedMMAA) Then
           MsgBox "Data tem que ser inferior a " + MDataPri(TxtSpedMMAA), vbExclamation, "Atenção !!!"
           TxtData.SetFocus: Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    CmdImportar.Visible = False
    CmdOkEfetivar.Visible = False
    If Button.Key = "CmdIncluir" Then
        CmdOkEfetivar.Visible = True
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        CmdOkEfetivar.Visible = True
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        CmdOkEfetivar.Visible = True
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        CmdOkEfetivar.Visible = True
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdGems" Then
        CmdOkEfetivar.Visible = True
        Opcao = "G"
        Desativa_Botao
        Gravar.Caption = "&Gerar Gems"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptRegistro.Visible = True
        OptData.Visible = True
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
       FrmRelLivEstInv.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivEstInv.Show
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
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    If Opcao = "G" Then
        GerarGems
        If (Transfer <> UCase("LivEstLote_GeraInventario") And Transfer <> UCase("LivEstLote_GeraGemsInventario")) Then
            MsgBox "Finalizado com sucesso!", vbInformation, "Atenção !!!"
        End If
        GoTo 10
    End If
    
    If Opcao = "A" And TxtGemsOk <> "" Then
       If MudaSpedOk = False Then
          MsgBox "Gerado Gems - Nada Mudado", vbExclamation, "Atenção !!!"
       End If
    Else
       Gravar_Tabela
    End If
    '****************************************************************************************************************************
    Limpa_Campos
    '****************************************************************************************************************************
10
    Gravar.Enabled = False
    TxtRegistro.SetFocus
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
    TblLivEstInv.MoveFirst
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
    If TblLivEstInv.BOF Then Exit Sub
    TblLivEstInv.MovePrevious
    If TblLivEstInv.BOF Then Exit Sub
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
    If TblLivEstInv.EOF Then Exit Sub
    TblLivEstInv.MoveNext
    If TblLivEstInv.EOF Then Exit Sub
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
    TblLivEstInv.MoveLast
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
    Navega.SelStart = TblLivEstInv.AbsolutePosition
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
    TblLivEstInv.MoveFirst
    TblLivEstInv.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivEstInv"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivEstInv"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    TblLivEstInv.MoveFirst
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
Private Sub OptData_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivEstInv"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivEstInv"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Data"
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    TblLivEstInv.MoveFirst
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
Private Sub TxtRegistro_DblClick()
        SQL = "SELECT Max(LivEstInv.Registro) AS Registro FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
        TxtRegistro = MNull(TblLivEstInv("Registro"))
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        SQL = "SELECT Max(LivEstInv.Registro) AS Registro FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblLivEstInv("Registro")) Then
            TxtRegistro = "1"
        Else
            TxtRegistro = CStr(Val(TblLivEstInv("Registro")) + 1)
        End If
        MascTip = "########": MascCpo = TxtRegistro: Mascara: TxtRegistro = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    End If
    Set TblLivEstInv = Nothing
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridLivEstInv.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRegistro_LostFocus()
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
    TxtRegistro = PFormat(TxtRegistro, "########")
    TxtRegistro = TblWorkEmp("Empresa") + Mid(TxtRegistro, 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtUsuario = "" Then TxtUsuario = UsuarioOracle
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivEstInv WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivEstInv.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Limpa_Campos
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "G" Then
            Ler_Tabela
            If TxtGemsOk <> "" Then
                MsgBox "Já Gerado Gems", vbExclamation, "Atenção !!!"
                TxtRegistro.SetFocus
                Exit Sub
            End If
        End If
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "G" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtRegistro.SetFocus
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
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtData_GotFocus()
    If TxtRegistro <> "" And (TxtData = "" Or Val(TxtData) = 0) Then
        TxtData = CStr(TblWorkEmp("Data"))
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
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
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub TxtCtaContabil_GotFocus()
    TxtCtaContabil.SelStart = 0
    TxtCtaContabil.SelLength = Len(TxtCtaContabil)
    TxtCtaContabil.BackColor = &H80000016
End Sub
Private Sub TxtCtaContabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCtaContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdItem(0).SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaContabil_LostFocus()
    TxtCtaContabil.BackColor = &H80000005
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdItem(0).SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtInvMesTp_GotFocus()
    TxtInvMesTp.SelStart = 0
    TxtInvMesTp.SelLength = Len(TxtInvMesTp)
    TxtInvMesTp.BackColor = &H80000016
End Sub
Private Sub TxtInvMesTp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInvMesTp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("1") Or KeyAscii = Asc("2") Or KeyAscii = Asc("3") Or KeyAscii = Asc("4") Or KeyAscii = Asc("5") Or KeyAscii = Asc("6") Or KeyAscii = Asc("8") Or KeyAscii = Asc("9") Or KeyAscii = Asc("C")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInvMesTp_LostFocus()
    TxtInvMesTp.BackColor = &H80000005
    SQL = "SELECT Registro FROM LivEstInv"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND   Data = " + MSqlDat(TxtData)
    SQL = SQL + " AND   InvMesTp = " + MSqlStr(TxtInvMesTp)
    SQL = SQL + " AND   Registro <> " + MSqlStr(TxtRegistro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "Já Existe Registro " + TblCons("Registro") + Chr(13) + "de Inventário para esta Data" + Chr(13) + "deste tipo ...", vbExclamation, "Atenção !!!"
        Set TblCons = Nothing
        TxtData.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtRegistro <> "" And Opcao = "A" Then
        SQL = " UPDATE LivEstInv SET " + Chr(13)
        SQL = SQL + " InvMesTp = " + MSqlStr(TxtInvMesTp) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        MudaSpedOk = True
    End If
    '****************************************************************************************************************************
    If TxtInvMesTp = "2" Then
       LblAliquota.Visible = True
       TxtAliquota.Visible = True
       DoEvents
    Else
       LblAliquota.Visible = False
       TxtAliquota.Visible = False
       DoEvents
    End If
End Sub
Private Sub TxtAliquota_GotFocus()
    TxtAliquota.SelStart = 0
    TxtAliquota.SelLength = Len(TxtAliquota)
    TxtAliquota.BackColor = &H80000016
End Sub
Private Sub TxtAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAliquota_LostFocus()
    TxtAliquota.BackColor = &H80000005
    If Len(TxtAliquota) <> 0 Then
        MascTip = "9#,##": MascCpo = TxtAliquota: Mascara: TxtAliquota = MascRet
    End If
End Sub
Private Sub TxtSped_GotFocus()
    TxtSped.SelStart = 0
    TxtSped.SelLength = Len(TxtSped)
    TxtSped.BackColor = &H80000016
End Sub
Private Sub TxtSped_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtSped_DblClick: KeyAscii = 0
End Sub
Private Sub TxtSped_LostFocus()
    TxtSped.BackColor = &H80000005
    '****************************************************************************************************************************
    If TxtRegistro <> "" And Opcao = "A" Then
        SQL = " UPDATE LivEstInv SET " + Chr(13)
        SQL = SQL + " Sped = " + MSqlStr(TxtSped) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        MudaSpedOk = True
    End If
    '****************************************************************************************************************************
End Sub
Private Sub TxtSped_Change()
    If Trim(TxtSped) = "" Then TxtSpedMMAA = ""
End Sub
Private Sub TxtSped_DblClick()
    If Trim(TxtSped) = "" Then TxtSped = "X": Sendkeys "{TAB}": Exit Sub
    If TxtSped = "X" Then TxtSped = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtSpedMMAA_GotFocus()
    TxtSpedMMAA.SelStart = 0
    TxtSpedMMAA.SelLength = Len(TxtSpedMMAA)
    TxtSpedMMAA.BackColor = &H80000016
End Sub
Private Sub TxtSpedMMAA_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then
       If TxtAliquota.Visible = True Then
          TxtAliquota.SetFocus
       Else
          TxtObservacao.SetFocus
       End If
    End If
End Sub
Private Sub TxtSpedMMAA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       If TxtAliquota.Visible = True Then
          TxtAliquota.SetFocus
       Else
          TxtObservacao.SetFocus
       End If
       Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSpedMMAA_LostFocus()
    '****************************************************************************************************************************
    TxtSpedMMAA.BackColor = &H80000005
    If MVal(TxtSpedMMAA) = 0 Then TxtSpedMMAA = ""
    If TxtSpedMMAA <> "" Then
       TxtSpedMMAA = PFormat(TxtSpedMMAA, "####")
       If Left(TxtSpedMMAA, 2) < "01" Or Left(TxtSpedMMAA, 2) > "12" Then TxtSpedMMAA.SetFocus
       If Right(TxtSpedMMAA, 2) < Right(TxtData, 2) Then TxtSpedMMAA.SetFocus
       If Right(TxtSpedMMAA, 2) > PFormat(Right(TxtData, 2) + 1, "##") Then TxtSpedMMAA.SetFocus
    Else
       Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtInvMesTp = "4" And CDate(TxtData) >= MDataPri(TxtSpedMMAA) Then
       MsgBox "Data tem que ser inferior a " + MDataPri(TxtSpedMMAA), vbExclamation, "Atenção !!!"
       TxtSpedMMAA = ""
       TxtData.SetFocus: Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtRegistro <> "" And Opcao = "A" Then
        SQL = " UPDATE LivEstInv SET " + Chr(13)
        SQL = SQL + " SpedMMAA = " + MSqlStr(TxtSpedMMAA) + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        MudaSpedOk = True
    End If
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** ITEM *************************************************************************
'*********************************************************************************************************************************
Private Sub CmdItem_GotFocus(Index As Integer)
    ScrollItem.Value = 0
    FraItemNavega.Left = 0
End Sub
Private Sub CmdItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdItem(Index).SetFocus
End Sub
Private Sub CmdItem_Click(Index As Integer)
    If TxtRegistro = "" Then Exit Sub
    If ColunaItemSel = "" Then ColunaItemSel = "Produto"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Quantidade As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Unitario As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Total As " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.IcmsCst As " + DBGridItem.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.IcmsDeb As " + DBGridItem.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.IcmsCre As " + DBGridItem.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.ImpostoRenda As " + DBGridItem.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.IcmsSt As " + DBGridItem.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Vl_Icms_Op As " + DBGridItem.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Vl_Bc_Icms_St As " + DBGridItem.Columns(11).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Vl_Icms_St As " + DBGridItem.Columns(12).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Vl_Fcp As " + DBGridItem.Columns(13).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " LivEstInvItemTmp.Produto = CadProduto.Codigo " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaItemSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivEstInvItemTmp.Produto"
        Else
            SQL = SQL + " ORDER BY LivEstInvItemTmp.Produto"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivEstInvItem.Close
        On Error GoTo 0
        TblGridLivEstInvItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridLivEstInvItem
        If Not (TblGridLivEstInvItem.EOF) Then TblGridLivEstInvItem.MoveFirst
        '************************************************************************************************************************
        CmdItemDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    If TxtGridItem(2) = "" Then TxtGridItem(2).SetFocus: Exit Sub
    If TxtGridItem(3) = "" Then TxtGridItem(3).SetFocus: Exit Sub
    If TxtGridItem(4) = "" Then TxtGridItem(4).SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivEstInvItemTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Produto = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivEstInvItemTmp (" + Chr(13)
        SQL = SQL + " Registro" + ", " + Chr(13)
        SQL = SQL + " Produto" + ", " + Chr(13)
        SQL = SQL + " Quantidade" + ", " + Chr(13)
        SQL = SQL + " Unitario" + ", " + Chr(13)
        SQL = SQL + " Total" + ", " + Chr(13)
        SQL = SQL + " IcmsCst" + ", " + Chr(13)
        SQL = SQL + " IcmsDeb" + ", " + Chr(13)
        SQL = SQL + " IcmsCre" + ", " + Chr(13)
        SQL = SQL + " ImpostoRenda" + ", " + Chr(13)
        SQL = SQL + " IcmsSt" + ", " + Chr(13)
        SQL = SQL + " Vl_Icms_Op" + ", " + Chr(13)
        SQL = SQL + " Vl_Bc_Icms_St" + ", " + Chr(13)
        SQL = SQL + " Vl_Icms_St" + ", " + Chr(13)
        SQL = SQL + " Vl_Fcp" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(3)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(4)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(5)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(6)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(7)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(8)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(9)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(10)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(11)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(12)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridItem(13)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
    For A = 0 To 13
        TxtGridItem(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Quantidade As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Unitario As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Total As " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.IcmsCst As " + DBGridItem.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.IcmsDeb As " + DBGridItem.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.IcmsCre As " + DBGridItem.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.ImpostoRenda As " + DBGridItem.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.IcmsSt As " + DBGridItem.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Vl_Icms_Op As " + DBGridItem.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Vl_Bc_Icms_St As " + DBGridItem.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Vl_Icms_St As " + DBGridItem.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Vl_Fcp As " + DBGridItem.Columns(13).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " LivEstInvItemTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY LivEstInvItemTmp.Produto"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivEstInvItem.Close
    On Error GoTo 0
    TblGridLivEstInvItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridLivEstInvItem
    If Not (TblGridLivEstInvItem.EOF) Then TblGridLivEstInvItem.MoveLast
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    If TblGridLivEstInvItem.RecordCount > 2 Then
        CmdItemScroll.Max = TblGridLivEstInvItem.RecordCount
    Else
        CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridLivEstInvItem.EOF) Then TblGridLivEstInvItem.MoveFirst
    CmdItemFirst.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridLivEstInvItem.BOF Then TblGridLivEstInvItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridLivEstInvItem.MoveFirst
    CmdItemPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridLivEstInvItem.EOF Then TblGridLivEstInvItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridLivEstInvItem.MoveLast
    CmdItemNext.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridLivEstInvItem.EOF) Then TblGridLivEstInvItem.MoveLast
    CmdItemLast.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivEstInvItem.EOF) Then TblGridLivEstInvItem.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridLivEstInvItem.EOF Then TblGridLivEstInvItem.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridLivEstInvItem.MoveLast
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 13
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 13
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    If TxtInvMesTp = "" Then
       TxtInvMesTp.SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
     If TxtInvMesTp = "1" And Index = 8 And MVal(TxtGridItem(8)) = 0 Then
         TxtGridItem(8) = TxtGridItem(4)
     End If
    '****************************************************************************************************************************
    TxtGridItem(Index).SelStart = 0
    TxtGridItem(Index).SelLength = Len(TxtGridItem(Index))
    TxtGridItem(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridItem(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollItem.Value = ScrollPosicao
    FraItemNavega.Left = -ScrollItem.Value
End Sub
Private Sub TxtGridItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridItem(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridItem(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridItem_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridItem(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridItem(2).SetFocus: Exit Sub
        If Index = 2 Then TxtGridItem(4).SetFocus: Exit Sub
        If TxtInvMesTp = "2" Then
            If Index > 5 Then
               CmdItem(0).SetFocus
               Exit Sub
            End If
            If TxtGridItem(5) = "000" Then
               TxtGridItem(7).SetFocus
               Exit Sub
            End If
        End If
        If TxtInvMesTp = "6" And Index = 4 Then
            TxtGridItem(10).SetFocus
            Exit Sub
        End If
        If (TxtInvMesTp = "1" And Index = 8) Or (TxtInvMesTp = "2" And Index = 7) Or (TxtInvMesTp = "8" And Index = 4) Or (TxtInvMesTp = "9" And Index = 4) Then
            CmdItem(0).SetFocus
        Else
            If TxtInvMesTp = "1" And Index = 4 Then
                TxtGridItem(8).SetFocus
                Exit Sub
            End If
            If TxtInvMesTp = "C" And Index = 4 Then
                TxtGridItem(9).SetFocus
                Exit Sub
            End If
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(13) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = ""                        'Nome
    Masc(2) = "9999999#,###"            'Quantidade
    Masc(3) = "999999#,######"            'Unitario
    Masc(4) = "99999999#,######"            'Total
    Masc(5) = ""                        'IcmsCst
    Masc(6) = "99999999#,##"            'IcmsDeb
    Masc(7) = "99999999#,##"            'IcmsCre
    Masc(8) = "99999999#,##"            'ImpostoRenda
    Masc(9) = "99999999#,##"            'IcmsSt
    Masc(10) = "99999999#,######"           'Vl_Icms_Op
    Masc(11) = "99999999#,######"           'Vl_Bc_Icms_St
    Masc(12) = "99999999#,######"           'Vl_Icms_St
    Masc(13) = "99999999#,######"           'Vl_Fcp
    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0) = "" And FocoPoint = False Then
        For A = 0 To 13
            TxtGridItem(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridItem(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridItem(Index): Mascara: TxtGridItem(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Produto As " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Nome As " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Quantidade As " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Unitario As " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Total As " + DBGridItem.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.IcmsCst As " + DBGridItem.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.IcmsDeb As " + DBGridItem.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.IcmsCre As " + DBGridItem.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.ImpostoRenda As " + DBGridItem.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.IcmsSt As " + DBGridItem.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Vl_Icms_Op As " + DBGridItem.Columns(10).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Vl_Bc_Icms_St As " + DBGridItem.Columns(11).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Vl_Icms_St As " + DBGridItem.Columns(12).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Vl_Fcp As " + DBGridItem.Columns(13).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " LivEstInvItemTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  LivEstInvItemTmp.Produto = " + MSqlStr(TxtGridItem(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 13
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridItem(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridItem(A): Mascara: TxtGridItem(A) = MascRet
                        End If
                    Else
                        TxtGridItem(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
                SQL = "SELECT * From CadProduto " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtGridItem(Index))
                If TxtInvMesTp = "9" Then
                   SQL = SQL + " AND   Codigo IN (SELECT Codigo FROM CadProduto WHERE Dip BETWEEN '22030000' AND '22039999'" + Chr(13)
                   SQL = SQL + "                  UNION" + Chr(13)
                   SQL = SQL + "                  SELECT Codigo FROM CadProduto WHERE Dip BETWEEN '24000000' AND '24999999'" + Chr(13)
                   SQL = SQL + "                 )" + Chr(13)
                End If
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    If TxtInvMesTp = "9" Then
                       MsgBox "Não Cadastrado ou Não é Cerveja ou Cigarro", vbExclamation, "Atenção"
                    Else
                       MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                    End If
                    TxtGridItem(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridItem(Index + 1) = TblCons("Nome")
                    If ChkBuscar.Value = True And MVal(TxtGridItem(2)) = 0 Then
                        '********************************************************************************************************************
                        Call VerEstoque("LivEstMovimento", TxtEmpresa, TxtGridItem(Index), TxtData, "Final")
                        '********************************************************************************************************************
                        TxtGridItem(2) = PFormat(EstoqueFimQtd, "9999999#,###")
                        TxtGridItem(3) = PFormat(EstoqueFimUni, "999999#,######")
                        TxtGridItem(4) = PFormat(EstoqueFimVlr, "99999999#,######")
                        '********************************************************************************************************************
                    End If
                End If
            End If
            Set TblCons = Nothing
        End If
     If Index = 2 Or Index = 4 Then
        If MVal(TxtGridItem(4)) <> 0 And MVal(TxtGridItem(2)) <> 0 Then
           TxtGridItem(3) = MFormat(MVal(TxtGridItem(4)) / MVal(TxtGridItem(2)), "999999#,####")
        Else
           TxtGridItem(3) = MFormat(0, "999999#,######")
        End If
         End If
    End If
    If Index = 4 Then
        If TxtInvMesTp = "9" Then
            TxtGridItem(5).Locked = True
            TxtGridItem(6).Locked = True
            TxtGridItem(7).Locked = True
            TxtGridItem(5) = "060"
            TxtGridItem(6) = PFormat(MVal(TxtGridItem(4)) * 4 / 100, "99999999#,##")
            TxtGridItem(7) = PFormat(MVal(TxtGridItem(4)) * 2 / 100, "99999999#,##")
        End If
    End If
    If Index = 5 Then
        If Len(TxtGridItem(Index)) <> 0 Then
           TxtGridItem(Index) = PFormat(TxtGridItem(Index), "###")
        End If
        If TxtInvMesTp = "2" Then
            If Not (TxtGridItem(Index) = "000" Or TxtGridItem(Index) = "040" Or TxtGridItem(Index) = "051" Or TxtGridItem(Index) = "060") Then
                MsgBox "Somente poderá ser 000 ou 040 ou 060", vbExclamation, "Atenção"
                TxtGridItem(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
        End If
        If TxtInvMesTp = "9" Then
            If Not (TxtGridItem(Index) = "060") Then
                MsgBox "Somente poderá ser 060", vbExclamation, "Atenção"
                TxtGridItem(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
        End If
        SQL = "SELECT * From LivSTributaria " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtGridItem(Index))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção"
            TxtGridItem(Index).SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
        If TxtInvMesTp = "2" Then
            If TxtGridItem(Index) = "000" Then
               TxtGridItem(Index + 1) = "0,00"
               TxtGridItem(Index + 1).Locked = True
               TxtGridItem(Index + 2).Locked = False
            End If
            If TxtGridItem(Index) = "040" Then
               TxtGridItem(Index + 1) = "0,00"
               TxtGridItem(Index + 1).Locked = True
               TxtGridItem(Index + 2).Locked = False
            End If
            If TxtGridItem(Index) = "051" Then
               TxtGridItem(Index + 1) = "0,00"
               TxtGridItem(Index + 1).Locked = True
               TxtGridItem(Index + 2).Locked = False
            End If
            If TxtGridItem(Index) = "060" Then
                TxtGridItem(Index + 2) = "0,00"
                TxtGridItem(Index + 2).Locked = True
                TxtGridItem(Index + 1).Locked = False
            End If
        End If

        If TxtInvMesTp = "9" Then
            TxtGridItem(Index + 1).Locked = True
            TxtGridItem(Index + 2).Locked = True
            TxtGridItem(Index + 1) = PFormat(MVal(TxtGridItem(4)) * 4 / 100, "99999999#,##")
            TxtGridItem(Index + 2) = PFormat(MVal(TxtGridItem(4)) * 2 / 100, "99999999#,##")
        End If
        If TxtGridItem(Index) = "051" Then
               TxtGridItem(6) = PFormat(MVal(TxtGridItem(4)) * MVal(TxtAliquota) / 100, "99999999#,##")
            End If
        End If
End Sub
Private Sub GerarGems()
    If Transfer = UCase("LivEstLote_GeraGemsInventario") Then GoTo Gerar
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja Realmente Gerar a Gems de Inventário ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then Unload Me: Exit Sub
    Me.Show
    DoEvents
    '****************************************************************************************************************************
Gerar:
    Dim AplicacaoCC(999) As String
    Dim AplicacaoVr(999) As Double
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '************************************************************************************************************************
    EmpSel = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    '   TESTA EXISTENCIA
    '************************************************************************************************************************
    SQL = "SELECT Registro  FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + AspTip + EmpSel + AspTip + Chr(13)
    SQL = SQL + " AND   TipoMovimento = " + AspTip + "777" + AspTip + Chr(13)
    SQL = SQL + " AND   TipoGems = " + MSqlStr("5") + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(TxtData)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If IntegracaoTerceiros = True Then
            SQL = "DELETE EstGemsFiscais WHERE Registro = " + MSqlStr(TblCons("Registro"))
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE EstGemsPagar WHERE Registro = " + MSqlStr(TblCons("Registro"))
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE EstGemsAplicacao WHERE Registro = " + MSqlStr(TblCons("Registro"))
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE EstGemsItem WHERE Registro = " + MSqlStr(TblCons("Registro"))
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE EstGems WHERE Registro = " + MSqlStr(TblCons("Registro"))
            AbreTabela.SqlSELECT (SQL)
        Else
            Me.Hide
            MsgBox "Já existe a Gems de Inventário : " + TblCons("Registro") + Chr(13) + Chr(13) + "   Para a empresa : " + EmpSel + " na data " + MascRet, vbExclamation, "Atenção ! ! !"
            Me.Show
        End If
    End If
    'CONDIÇÃO DESNECESSARIA, POIS SE DELETA ACIMA TERÁ QUE GERAR NOVAMENTE
    'If TblCons.EOF Then
        Quantidade = 0
        CUSTO = 0: CustoTotal = 0
        AplicacaoTT = 0: AcTipo = ""
        For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
        '********************************************************************************************************************
        GoSub GeraHead
        '********************************************************************************************************************
        SQL = " SELECT * FROM LivEstInvItemTmp ORDER BY Produto"
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        Termometro.Visible = True
        Set TblConsPro = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsPro.EOF) Then
           TblConsPro.MoveFirst
           While Not (TblConsPro.EOF)
               Produto = TblConsPro("Produto")
               Quantidade = TblConsPro("Quantidade")
               CUSTO = TblConsPro("Unitario")
               CustoTotal = TblConsPro("Total")
               GoSub GeraProduto
               Termometro.Value = Termometro.Value + 1: DoEvents
               TblConsPro.MoveNext
            Wend
        End If
        '********************************************************************************************************************
        GoSub GeraAplicacao
        '********************************************************************************************************************
        Termometro.Value = Termometro.Max
        Set TblConsPro = Nothing
    'End If
    '********************************************************************************************************************
    SQL = " UPDATE LivEstInv SET GemsOk = 'X' WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    Limpa_Campos
    Termometro.Visible = False
    Exit Sub
GeraHead:
        '************************************************************************************************************************
        '***************************************** HEAD GEMS ********************************************************************
        '************************************************************************************************************************
        Arquivo.BeginTrans
        '************************************************************************************************************************
        TipoGems = "5"
        EmpresaSaida = TxtEmpresa
        EmpresaEntrada = TxtEmpresa
        Pedido = ""
        Data = TxtData
        Documento = Format(TxtData, "DDMMYY")
        DocumentoEspecie = "RQ"
        DocumentoSerie = ""
        DocumentoData = TxtData
        '************************************************************************************************************************
        SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Cnpj = TblCons("Cnpj")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + Cnpj + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DocumentoEmitente = TblCons("Codigo")
        Set TblCons = Nothing
        Prazo = ""
        TipoMovimento = "777"
        Cfop = "0000"
        Ipi = ""
        Icms = ""
        SegFrete = ""
        Desconto = ""
        BaseIpi = ""
        BaseIcms = ""
        ValorContabil = ""
        ValorTotal = ""
        Aplicacao = ""
        Observacao = "GERADO BASE LIVESTINV REG :" + TxtRegistro
        UsuarioCadatro = UsuarioOracle
        UsuarioContabil = ""
        FreteItem = ""
        FreteAliquota = ""
        DescontoItem = ""
        UsuarioCadastro = UsuarioOracle
        UsuarioContabil = UsuarioOracle
        UsuarioProduto = UsuarioOracle
        UsuarioAplicacao = UsuarioOracle
        UsuarioPagar = ""
        UsuarioFiscal = ""
        '***********************************************************************************************************************
        EmpCod = EmpresaSaida
        '****************************************************************************************************************************
''''        If LogLivro = False Then
''''            If RegistroPadrao = True Then
''''               SQL = " SELECT Registro " + Chr(13)
''''               SQL = SQL + " FROM ( " + Chr(13)
''''               SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
''''               SQL = SQL + "  MINUS" + Chr(13)
''''               SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
''''               SQL = SQL + "  )" + Chr(13)
''''               SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
''''               Set TblEstGems = AbreTabela.SqlSELECT(SQL)
''''               Registro = TblEstGems("Registro")
''''               Set TblEstGems = Nothing
''''            Else
''''                SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
''''                SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
''''                Set TblCons = AbreTabela.SqlSELECT(SQL)
''''                If IsNull(TblCons("Registro")) Then
''''                    Registro = EmpCod + "000001"
''''                Else
''''                    Registro = CStr(Val(TblCons("Registro")) + 1)
''''                End If
''''                Set TblCons = Nothing
''''            End If
''''        Else
            SQL = " SELECT " + UsuarioOracle + ".EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
            Set TblEstGems = AbreTabela.SqlSELECT(SQL)
            Registro = EmpCod + PFormat(TblEstGems("Reg"), "######")
            Set TblEstGems = Nothing
''''        End If
               '************************************************************************************************************************
                Registro = PFormat(Registro, "################")
                '************************************************************************************************************************
                
            
            
        '************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################"
        '***************************************** CADASTRO 1 *******************************************************************
        LblNavegacao = LblNavegacao + " GERANDO GEMS " + Registro: DoEvents
        '***************************************** CADASTRO 1 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        '***************************************** CONTABIL 2 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        If IsNull(DocumentoData) Then DocumentoData = CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY"))
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "CFOP": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "A4"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "InvMesTp": CpoTxt(NCpo) = InvMesTp: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        '***************************************** PRODUTO 3 ********************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '***************************************** APLICACAO 4 ******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM EstGems WHERE Registro = " + AspTip + Registro + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            Registro = CStr(Val(Registro) + 1)
            MascTip = "################": MascCpo = Registro: Mascara: Registro = MascRet
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO EstGems(" + Chr(13)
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
                    CpoDad = AspTip + Trim(MascRet) + AspTip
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
        '************************************************************************************************************************
        Arquivo.CommitTrans
        '************************************************************************************************************************
        Return
GeraProduto:
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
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
        SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + Produto + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr("1") + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Quantidade: Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = MVal(Quantidade) * MVal(CUSTO): Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = CUSTO: Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        SQL = SQL + "NULL" + "," + Chr(13)
        SQL = SQL + "NULL" + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Return
GeraAplicacao:
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        If AplicacaoTT = 0 Then Return
        For A = 1 To 999
            If AplicacaoVr(A) <> 0 Then
                SQL = "SELECT Codigo FROM CadCCusto WHERE "
                SQL = SQL + "Referencia = " + AspTip + AplicacaoCC(A) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                CCusto = TblCons("Codigo")
                Set TblCons = Nothing
                SQL = " INSERT INTO EstGemsAplicacao(" + Chr(13)
                SQL = SQL + " Registro," + Chr(13)
                SQL = SQL + " CCusto ," + Chr(13)
                SQL = SQL + " TipoMovimento ," + Chr(13)
                SQL = SQL + " Valor ," + Chr(13)
                SQL = SQL + " Fator ," + Chr(13)
                SQL = SQL + " Percentual)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + CCusto + AspTip + "," + Chr(13)
                SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A): Mascara
                SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                MascTip = "99999999#.##": MascCpo = AplicacaoVr(A) / AplicacaoTT * 100: Mascara
                SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
                SQL = SQL + AspTip + MascRet + AspTip + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
        AplicacaoTT = 0
        For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
            '********************************************************************************************************************
            Return
End Sub
Private Sub GeraInventario()
    Opcao = "I"
    Desativa_Botao
    Gravar.Caption = "&Incluir"
    Gravar.Enabled = False
    DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE LivEstInvItem " + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro FROM LivEstInv " + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    )"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " DELETE LivEstInv " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    '******************************************************************************************************
    '******************************************************************************************************
    SQL = "SELECT ChaveRegistro  FROM  " + CaminhoSistemaTerceiros + ".VI_SL_Inventario" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlNum(Vinculo_EmpresaLinnerSuperus(TblWorkEmp("Empresa"))) + Chr(13)
    SQL = SQL + " AND   Data    = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   ROWNUM = 1"
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivEstInv.EOF) Then
       ChaveRegistro = TblLivEstInv("ChaveRegistro")
    End If
    Set TblLivEstInv = Nothing
    '************************************************************************************************************************
    If MNull(ChaveRegistro) <> "" Then
        Data = Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY")
        Empresa = PFormat(CStr(TblWorkEmp("Empresa")), "##")
        Observacao = " INTEGRAÇÃO EM LOTE DO INVENTÁRIO : " + CStr(ChaveRegistro)
        GemsOk = ""
        '******************************************************************************************************
        '******************************************************************************************************
        '******************************************************************************************************
        Registro = TxtRegistro
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivEstInv(" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Data," + Chr(13)
        SQL = SQL + "Empresa," + Chr(13)
        SQL = SQL + "Observacao," + Chr(13)
        SQL = SQL + "RegFiscal," + Chr(13)
        SQL = SQL + "GemsOK)" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlDat(Data) + "," + Chr(13)
        SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)
        SQL = SQL + MSqlStr(Observacao) + "," + Chr(13)
        SQL = SQL + MSqlStr(RegFiscal) + "," + Chr(13)
        SQL = SQL + MSqlStr(GemsOk) + Chr(13)
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO LivEstInvItem (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Quantidade," + Chr(13)
        SQL = SQL + " Unitario," + Chr(13)
        SQL = SQL + " Total)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " (NVL(SUM(V.Quantidade),0))  AS Quantidade," + Chr(13)
        SQL = SQL + "''," + Chr(13)
        SQL = SQL + " (NVL(SUM(V.Total),0))  AS Total" + Chr(13)
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_Inventario" + Link + "  V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlNum(Vinculo_EmpresaLinnerSuperus(TblWorkEmp("Empresa"))) + Chr(13)
        SQL = SQL + " AND   Data    = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE LivEstInvItem" + Chr(13)
        SQL = SQL + "SET Unitario = Total / Quantidade" + Chr(13)
        SQL = SQL + "WHERE Registro = " + MSqlNum(Registro) + Chr(13)
        SQL = SQL + "AND Quantidade > 0"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "UPDATE LivEstInvItem " + Chr(13)
        SQL = SQL + "SET Unitario = 0, Total = 0, Quantidade = 0 " + Chr(13)
        SQL = SQL + "WHERE Registro = " + MSqlNum(Registro) + Chr(13)
        SQL = SQL + "AND Quantidade <= 0 "
        AbreTabela.SqlSELECT (SQL)
    End If
    Unload Me
End Sub
Private Sub GeraGemsInventario()
    Opcao = "G"
    Desativa_Botao
    Gravar.Caption = "&Gerar Gems"
    Gravar.Enabled = False
    DoEvents
    '************************************************************************************************************************
    SQL = "SELECT Registro  FROM LivEstInv" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data    = " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivEstInv.EOF) Then
       TxtRegistro = TblLivEstInv("Registro")
       Registro = TblLivEstInv("Registro")
       Ler_Tabela
       GerarGems
    End If
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    Set TblLivEstInv = Nothing
    '************************************************************************************************************************
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
