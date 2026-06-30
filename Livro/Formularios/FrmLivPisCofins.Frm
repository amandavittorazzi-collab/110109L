VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivPisCofins 
   Caption         =   "Conferência de Débito e Crédito"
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
   Icon            =   "FrmLivPisCofins.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraCfop 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.Frame FraImportar 
         Height          =   5900
         Left            =   10860
         TabIndex        =   73
         Top             =   -3390
         Visible         =   0   'False
         Width           =   11355
         Begin VBUProgressBarControl.VBUProgress Xtermometro 
            Height          =   345
            Left            =   180
            Top             =   5430
            Visible         =   0   'False
            Width           =   10995
            _ExtentX        =   19394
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
            FillColor       =   65280
            Picture         =   "FrmLivPisCofins.frx":08CA
            FillStyle       =   1
            Value           =   50
         End
         Begin VB.CommandButton CmdImportarOk 
            Caption         =   "&Importar"
            Height          =   800
            Left            =   120
            Picture         =   "FrmLivPisCofins.frx":08E6
            Style           =   1  'Graphical
            TabIndex        =   84
            Top             =   4500
            Width           =   2900
         End
         Begin VB.CommandButton CmdImportarCancel 
            Caption         =   "&Cancelar"
            Height          =   800
            Left            =   3100
            Picture         =   "FrmLivPisCofins.frx":11B0
            Style           =   1  'Graphical
            TabIndex        =   85
            Top             =   4500
            Width           =   2900
         End
         Begin VB.Frame Frame2 
            Height          =   645
            Left            =   100
            TabIndex        =   86
            Top             =   3810
            Width           =   5900
            Begin VB.CheckBox ChkTipo 
               Caption         =   "Compras e Despesas  "
               Height          =   225
               Index           =   0
               Left            =   120
               TabIndex        =   91
               Top             =   150
               Value           =   1  'Checked
               Width           =   2055
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "Devoluções de Clientes"
               Height          =   225
               Index           =   1
               Left            =   120
               TabIndex        =   90
               Top             =   360
               Value           =   1  'Checked
               Width           =   1995
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   " Saídas Base Faturamento"
               Height          =   225
               Index           =   2
               Left            =   2190
               TabIndex        =   89
               Top             =   150
               Value           =   1  'Checked
               Width           =   2280
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "Devolução a Fornecedores"
               Height          =   225
               Index           =   3
               Left            =   2190
               TabIndex        =   88
               Top             =   360
               Value           =   1  'Checked
               Width           =   2280
            End
            Begin VB.CheckBox ChkTipo 
               Caption         =   "Vendas ECF"
               Height          =   225
               Index           =   4
               Left            =   4590
               TabIndex        =   87
               Top             =   240
               Value           =   1  'Checked
               Width           =   1215
            End
         End
         Begin VB.Label LblImpEmpresa 
            AutoSize        =   -1  'True
            Caption         =   "EMPRESA : 01"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   36
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   510
            TabIndex        =   94
            Top             =   1440
            Width           =   5010
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   4530
            Left            =   6240
            Picture         =   "FrmLivPisCofins.frx":1A7A
            Stretch         =   -1  'True
            Top             =   270
            Width           =   4860
         End
         Begin VB.Label LblMens 
            Alignment       =   2  'Center
            Caption         =   "LblMens"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   6120
            TabIndex        =   92
            Top             =   5070
            Visible         =   0   'False
            Width           =   5055
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "IMPORTAÇÃO DE DADOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   360
            Left            =   1140
            TabIndex        =   83
            Top             =   390
            Width           =   3735
         End
      End
      Begin VB.Frame FraVincCfop 
         Height          =   5900
         Left            =   10890
         TabIndex        =   74
         Top             =   2580
         Visible         =   0   'False
         Width           =   11355
         Begin VB.CommandButton CmdCfopOk 
            Caption         =   "&Ok"
            Height          =   435
            Left            =   150
            TabIndex        =   81
            Top             =   5220
            Width           =   10965
         End
         Begin VB.ListBox ListaCfop 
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
            Height          =   3630
            Left            =   200
            Sorted          =   -1  'True
            TabIndex        =   78
            Top             =   1300
            Width           =   5150
         End
         Begin VB.ListBox ListaCfopSelecionado 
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
            Height          =   3630
            Left            =   6000
            Sorted          =   -1  'True
            TabIndex        =   77
            Top             =   1300
            Width           =   5150
         End
         Begin VB.CommandButton CmdNenhumCfop 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   5500
            Picture         =   "FrmLivPisCofins.frx":AF14
            Style           =   1  'Graphical
            TabIndex        =   76
            Top             =   3225
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosCfop 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   5500
            Picture         =   "FrmLivPisCofins.frx":B0DE
            Style           =   1  'Graphical
            TabIndex        =   75
            Top             =   2835
            Width           =   350
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "VÍNCULOS DE CFOP VÁLIDOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   24
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   495
            Left            =   2070
            TabIndex        =   82
            Top             =   270
            Width           =   7215
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "CFOP"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   200
            TabIndex        =   80
            Top             =   1000
            Width           =   5150
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   6000
            TabIndex        =   79
            Top             =   1000
            Width           =   5150
         End
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   3915
         Left            =   210
         TabIndex        =   1
         Top             =   480
         Width           =   11000
         _ExtentX        =   19394
         _ExtentY        =   6906
         _Version        =   393216
         Style           =   1
         Tabs            =   5
         TabsPerRow      =   5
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
         TabCaption(0)   =   "  Compras e Despesas  "
         TabPicture(0)   =   "FrmLivPisCofins.frx":B2A8
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraGemsPrincipal"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "   Devoluções de Clientes  "
         TabPicture(1)   =   "FrmLivPisCofins.frx":B2C4
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraPedidoDvCliPrincipal"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   " Saídas Base Faturamento "
         TabPicture(2)   =   "FrmLivPisCofins.frx":B2E0
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraPedidoPrincipal"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "      Devolução  a  Fornecedores   "
         TabPicture(3)   =   "FrmLivPisCofins.frx":B2FC
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraPedidoDvPrincipal"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "         Vendas ECF       "
         TabPicture(4)   =   "FrmLivPisCofins.frx":B318
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "FraEcfPrincipal"
         Tab(4).ControlCount=   1
         Begin VB.Frame FraEcfPrincipal 
            Caption         =   "FraEcfPrincipal"
            Height          =   3105
            Left            =   -74800
            TabIndex        =   42
            Top             =   300
            Width           =   10500
            Begin VB.Frame FraEcf 
               Caption         =   "FraEcf"
               Height          =   2800
               Left            =   100
               TabIndex        =   43
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollEcf 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   500
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   44
                  Top             =   2340
                  Value           =   100
                  Width           =   9600
               End
               Begin VB.Frame FraEcfBase 
                  Caption         =   "FraEcfBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   45
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraEcfNavega 
                     Caption         =   "FraEcfNavega"
                     Height          =   1900
                     Left            =   150
                     TabIndex        =   46
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridEcf 
                        Bindings        =   "FrmLivPisCofins.frx":B334
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   47
                        Top             =   250
                        Width           =   15000
                        _ExtentX        =   26458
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
                           DataField       =   "Ecf"
                           Caption         =   "Ecf"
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
                           DataField       =   "PisBase"
                           Caption         =   "Pis Base"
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
                           DataField       =   "PisImposto"
                           Caption         =   "Pis Imposto"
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
                           DataField       =   "CofinsBase"
                           Caption         =   "Cofins Base"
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
                        BeginProperty Column04 
                           DataField       =   "CofinsImposto"
                           Caption         =   "CofinsImposto"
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
                           DataField       =   "ValorContabil"
                           Caption         =   "ValorContabil"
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
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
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
                        EndProperty
                     End
                  End
               End
               Begin VB.CommandButton CmdEcfFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":B34C
                  Style           =   1  'Graphical
                  TabIndex        =   48
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEcfPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":BC16
                  Style           =   1  'Graphical
                  TabIndex        =   49
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEcfNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":C4E0
                  Style           =   1  'Graphical
                  TabIndex        =   50
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdEcfLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":CDAA
                  Style           =   1  'Graphical
                  TabIndex        =   51
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
         End
         Begin VB.Frame FraPedidoDvPrincipal 
            Caption         =   "FraPedidoDvPrincipal"
            Height          =   3105
            Left            =   -74800
            TabIndex        =   32
            Top             =   300
            Width           =   10500
            Begin VB.Frame FraPedidoDv 
               Caption         =   "FraPedidoDv"
               Height          =   2800
               Left            =   100
               TabIndex        =   33
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollPedidoDv 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   500
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   34
                  Top             =   2340
                  Value           =   100
                  Width           =   9600
               End
               Begin VB.Frame FraPedidoDvBase 
                  Caption         =   "FraPedidoDvBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   35
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraPedidoDvNavega 
                     Caption         =   "FraPedidoDvNavega"
                     Height          =   1900
                     Left            =   150
                     TabIndex        =   36
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridPedidoDv 
                        Bindings        =   "FrmLivPisCofins.frx":D674
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   37
                        Top             =   250
                        Width           =   15000
                        _ExtentX        =   26458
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
                           DataField       =   "Pedido"
                           Caption         =   "Pedido"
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
                           DataField       =   "PisBase"
                           Caption         =   "PisBase"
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
                           DataField       =   "PisImposto"
                           Caption         =   "Pis Imposto"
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
                           DataField       =   "CofinsBase"
                           Caption         =   "Cofins Base"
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
                        BeginProperty Column04 
                           DataField       =   "CofinsImposto"
                           Caption         =   "CofinsImposto"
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
                           DataField       =   "ValorContabil"
                           Caption         =   "ValorContabil"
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
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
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
                        EndProperty
                     End
                  End
               End
               Begin VB.CommandButton CmdPedidoDvFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":D68C
                  Style           =   1  'Graphical
                  TabIndex        =   38
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoDvPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":DF56
                  Style           =   1  'Graphical
                  TabIndex        =   39
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoDvNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":E820
                  Style           =   1  'Graphical
                  TabIndex        =   40
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoDvLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":F0EA
                  Style           =   1  'Graphical
                  TabIndex        =   41
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
         End
         Begin VB.Frame FraPedidoPrincipal 
            Caption         =   "FraPedidoPrincipal"
            Height          =   3105
            Left            =   -74800
            TabIndex        =   22
            Top             =   300
            Width           =   10500
            Begin VB.Frame FraPedido 
               Caption         =   "FraPedido"
               Height          =   2800
               Left            =   100
               TabIndex        =   23
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollPedido 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   500
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   24
                  Top             =   2340
                  Value           =   100
                  Width           =   9600
               End
               Begin VB.Frame FraPedidoBase 
                  Caption         =   "FraPedidoBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   25
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraPedidoNavega 
                     Caption         =   "FraPedidoNavega"
                     Height          =   1900
                     Left            =   150
                     TabIndex        =   26
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridPedido 
                        Bindings        =   "FrmLivPisCofins.frx":F9B4
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   27
                        Top             =   250
                        Width           =   15000
                        _ExtentX        =   26458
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
                           DataField       =   "Pedido"
                           Caption         =   "Pedido"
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
                           DataField       =   "PisBase"
                           Caption         =   "Pis Base"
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
                           DataField       =   "PisImposto"
                           Caption         =   "Pis Imposto"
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
                           DataField       =   "CofinsBase"
                           Caption         =   "Cofins Base"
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
                        BeginProperty Column04 
                           DataField       =   "CofinsImposto"
                           Caption         =   "CofinsImposto"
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
                           DataField       =   "ValorContabil"
                           Caption         =   "ValorContabil"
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
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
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
                        EndProperty
                     End
                  End
               End
               Begin VB.CommandButton CmdPedidoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":F9CC
                  Style           =   1  'Graphical
                  TabIndex        =   28
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":10296
                  Style           =   1  'Graphical
                  TabIndex        =   29
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":10B60
                  Style           =   1  'Graphical
                  TabIndex        =   30
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":1142A
                  Style           =   1  'Graphical
                  TabIndex        =   31
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
         End
         Begin VB.Frame FraPedidoDvCliPrincipal 
            Caption         =   "FraGemsDvPrincipal"
            Height          =   3105
            Left            =   -74800
            TabIndex        =   12
            Top             =   300
            Width           =   10500
            Begin VB.Frame FraPedidoDvCli 
               Caption         =   "FraGemsDv"
               Height          =   2800
               Left            =   100
               TabIndex        =   13
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollPedidoDvCli 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   500
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   14
                  Top             =   2340
                  Value           =   100
                  Width           =   9600
               End
               Begin VB.Frame FraPedidoDvCliBase 
                  Caption         =   "FraGemsDvBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   15
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraPedidoDvCliNavega 
                     Caption         =   "FraGemsDvNavega"
                     Height          =   1900
                     Left            =   150
                     TabIndex        =   16
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridPedidoDvCli 
                        Bindings        =   "FrmLivPisCofins.frx":11CF4
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   17
                        Top             =   250
                        Width           =   15000
                        _ExtentX        =   26458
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
                        ColumnCount     =   11
                        BeginProperty Column00 
                           DataField       =   "Pedido"
                           Caption         =   "Pedido"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   "0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column01 
                           DataField       =   "PisBase"
                           Caption         =   "Pis Base"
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
                           DataField       =   "PisImposto"
                           Caption         =   "Pis Imposto"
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
                           DataField       =   "CofinsBase"
                           Caption         =   "Cofins Base"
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
                        BeginProperty Column04 
                           DataField       =   "CofinsImposto"
                           Caption         =   "CofinsImposto"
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
                           DataField       =   "Tributado"
                           Caption         =   "Tributado"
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
                           DataField       =   "Isento"
                           Caption         =   "Isento"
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
                           DataField       =   "Outras"
                           Caption         =   "Outras"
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
                           DataField       =   "ST"
                           Caption         =   "ST"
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
                           DataField       =   "ValorContabil"
                           Caption         =   "ValorContabil"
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
                           DataField       =   "IcmsST"
                           Caption         =   "IcmsST"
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
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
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
                        EndProperty
                     End
                  End
               End
               Begin VB.CommandButton CmdPedidoDvCliFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":11D0C
                  Style           =   1  'Graphical
                  TabIndex        =   18
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoDvCliPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":125D6
                  Style           =   1  'Graphical
                  TabIndex        =   19
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoDvCliNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":12EA0
                  Style           =   1  'Graphical
                  TabIndex        =   20
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPedidoDvCliLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":1376A
                  Style           =   1  'Graphical
                  TabIndex        =   21
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
         End
         Begin VB.Frame FraGemsPrincipal 
            Caption         =   "FraGemsPrincipal"
            Height          =   3105
            Left            =   200
            TabIndex        =   2
            Top             =   300
            Width           =   10500
            Begin VB.Frame FraGems 
               Caption         =   "FraGems"
               Height          =   2800
               Left            =   100
               TabIndex        =   3
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollGems 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   500
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   4
                  Top             =   2340
                  Value           =   100
                  Width           =   9600
               End
               Begin VB.Frame FraGemsBase 
                  Caption         =   "FraGemsBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   5
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraGemsNavega 
                     Caption         =   "FraGemsNavega"
                     Height          =   1900
                     Left            =   150
                     TabIndex        =   6
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridGems 
                        Bindings        =   "FrmLivPisCofins.frx":14034
                        Height          =   1900
                        Left            =   100
                        TabIndex        =   7
                        Top             =   250
                        Width           =   15000
                        _ExtentX        =   26458
                        _ExtentY        =   3360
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
                           DataField       =   "Gems"
                           Caption         =   "Gems"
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
                           DataField       =   "PisBase"
                           Caption         =   "Pis Base"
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
                           DataField       =   "PisImposto"
                           Caption         =   "Pis Imposto"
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
                           DataField       =   "CofinsBase"
                           Caption         =   "Cofins Base"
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
                        BeginProperty Column04 
                           DataField       =   "CofinsImposto"
                           Caption         =   "CofinsImposto"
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
                           DataField       =   "ValorContabil"
                           Caption         =   "ValorContabil"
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
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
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
                        EndProperty
                     End
                  End
               End
               Begin VB.CommandButton CmdGemsFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":1404C
                  Style           =   1  'Graphical
                  TabIndex        =   8
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdGemsPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":14916
                  Style           =   1  'Graphical
                  TabIndex        =   9
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdGemsNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":151E0
                  Style           =   1  'Graphical
                  TabIndex        =   10
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdGemsLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmLivPisCofins.frx":15AAA
                  Style           =   1  'Graphical
                  TabIndex        =   11
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
         End
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1110
         MaxLength       =   10
         TabIndex        =   57
         Top             =   165
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   4080
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   59
         Top             =   165
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   9930
         MaxLength       =   10
         TabIndex        =   62
         Top             =   165
         Width           =   1200
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   63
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
         TabIndex        =   64
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivPisCofins.frx":16374
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   65
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivPisCofins.frx":16AC6
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   66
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
         TabIndex        =   67
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivPisCofins.frx":17218
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   68
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivPisCofins.frx":1796A
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5535
         TabIndex        =   69
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptData 
         Caption         =   "Data"
         Height          =   195
         Left            =   7360
         TabIndex        =   70
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10980
         Top             =   5520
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
         Left            =   -60
         Top             =   5400
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   11
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":180BC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":183D8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":186F4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":18A10
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":192EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":19608
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":19A5C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":19EB0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":1A1CC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":1A4E6
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivPisCofins.frx":1A800
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10620
         TabIndex        =   72
         ToolTipText     =   "EFETIVAR"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivPisCofins.frx":1AD9A
      End
      Begin VB.Label LblTab 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   375
         Left            =   210
         TabIndex        =   93
         Top             =   4440
         Width           =   10725
      End
      Begin VB.Label LblPisTot 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   270
         Left            =   570
         TabIndex        =   53
         Top             =   4800
         Width           =   4500
      End
      Begin VB.Label LblCofinsTot 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   270
         Left            =   5910
         TabIndex        =   55
         Top             =   4800
         Width           =   4500
      End
      Begin VB.Label LblCofins 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "COFINS:"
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
         Height          =   210
         Left            =   5220
         TabIndex        =   54
         Top             =   4800
         Width           =   630
      End
      Begin VB.Label LblPis 
         Alignment       =   1  'Right Justify
         Caption         =   "PIS :"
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
         Height          =   210
         Left            =   195
         TabIndex        =   52
         Top             =   4800
         Width           =   345
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   270
         TabIndex        =   56
         Top             =   165
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   3270
         TabIndex        =   58
         Top             =   165
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   4545
         TabIndex        =   60
         Top             =   165
         Width           =   4575
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   9390
         TabIndex        =   61
         Top             =   165
         Width           =   420
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   71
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
         NumButtons      =   14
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
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdCfop"
            Object.ToolTipText     =   "Filtros de CFOP"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivPisCofins"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivPisCofins As Recordset
Dim TblLivPisCofinsAux As Recordset
'*********************************************************************************************************************************
Dim DtIni As String
Dim DtIniSql As String
Dim DtFin As String
Dim DtFinSql As String
Dim DataBase As String
Dim Registro As String
Dim Titulo As String
Dim Incluir As Boolean
'*********************************************************************************************************************************
Dim TabelaCriada As String
'*********************************************************************************************************************************
'************************************************** GEMS *************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridLivPisCofinsGems As Recordset
Attribute TblGridLivPisCofinsGems.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** PEDIDODVCLI ******************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridLivPisCofinsPedidoDvCli As Recordset
Attribute TblGridLivPisCofinsPedidoDvCli.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** PEDIDO ***********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridLivPisCofinsPedido As Recordset
Attribute TblGridLivPisCofinsPedido.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** PEDIDODV *********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridLivPisCofinsPedidoDv As Recordset
Attribute TblGridLivPisCofinsPedidoDv.VB_VarHelpID = -1
'*********************************************************************************************************************************
'************************************************** ECF **************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridLivPisCofinsEcf As Recordset
Attribute TblGridLivPisCofinsEcf.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    'AjustarDifEcf
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivPisCofinsGemsTmp"
    IndiceTmp = "Gems"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    Set TblGridLivPisCofinsGems = New Recordset
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLI ******************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivPisCofinsPedidoDvCliTmp"
    IndiceTmp = "Pedido"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLI ******************************************************************
    '****************************************************************************************************************************
    Set TblGridLivPisCofinsPedidoDvCli = New Recordset
    '****************************************************************************************************************************
    '********************************************* PEDIDO ***********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivPisCofinsPedidoTmp"
    IndiceTmp = "Pedido"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* PEDIDO ***********************************************************************
    '****************************************************************************************************************************
    Set TblGridLivPisCofinsPedido = New Recordset
    '****************************************************************************************************************************
    '********************************************* PEDIDODV *********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivPisCofinsPedidoDvTmp"
    IndiceTmp = "Pedido"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* PEDIDODV *********************************************************************
    '****************************************************************************************************************************
    Set TblGridLivPisCofinsPedidoDv = New Recordset
    '****************************************************************************************************************************
    '********************************************* ECF **************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivPisCofinsEcfTmp"
    IndiceTmp = "Ecf"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* ECF **************************************************************************
    '****************************************************************************************************************************
    Set TblGridLivPisCofinsEcf = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    FraImportar.Top = 0
    FraImportar.Left = 0
    '****************************************************************************************************************************
    FraVincCfop.Top = 0
    FraVincCfop.Left = 0
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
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
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Visible = False
    TlbOpcoes.Buttons(2).Visible = False
    TlbOpcoes.Buttons(3).Visible = False
    '****************************************************************************************************************************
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
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM LivPisCofins WHERE Registro = " + MSqlStr(TblLivPisCofins("Registro"))
    Set TblLivPisCofinsAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivPisCofinsAux("Registro"))) Then TxtRegistro = Trim(TblLivPisCofinsAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivPisCofinsAux("Empresa"))) Then TxtEmpresa = Trim(TblLivPisCofinsAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivPisCofinsAux("Data"))) Then TxtData = Trim(TblLivPisCofinsAux("Data")) Else TxtData = ""
    DescricaoEmpresa
    Registro = TxtRegistro
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayGems
    '****************************************************************************************************************************
    DisplayPedidoDvCli
    '****************************************************************************************************************************
    DisplayPedido
    '****************************************************************************************************************************
    DisplayPedidoDv
    '****************************************************************************************************************************
    DisplayEcf
    '****************************************************************************************************************************
    TabNavegacao_Click (0)
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsGemsTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivPisCofinsGemsTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivPisCofinsGems " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLI ******************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoDvCliTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivPisCofinsPedidoDvCliTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivPisCofinsPedidoDvCli " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDO ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivPisCofinsPedidoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivPisCofinsPedido " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDODV *********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoDvTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivPisCofinsPedidoDvTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivPisCofinsPedidoDv " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* ECF **************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsEcfTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivPisCofinsEcfTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivPisCofinsEcf " + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsGems WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLI ******************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoDvCli WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDO ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedido WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDODV *********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoDv WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* ECF **************************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsEcf WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* GEMSICMS *********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsGemsIcms WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLIICMS **************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoDvCliIcms WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDOICMS *******************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoIcms WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* PEDIDODVICMS *****************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsPedidoDvIcms WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* ECFICMS **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivPisCofinsEcfIcms WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivPisCofins WHERE Registro=" + MSqlStr(TxtRegistro)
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
        SQL = "SELECT Max(Registro) FROM LivPisCofins"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRegistro = 0
        If Not (TblCons.EOF) Then MaxRegistro = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM LivPisCofins WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtRegistro) < Val(MaxRegistro) Then TxtRegistro = MaxRegistro
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
            CpoTxt(1) = TxtRegistro
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO LivPisCofins(" + Chr(13)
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
        If Mult = True Then
            '********************************************************************************************************************
            '************************************* GEMS *************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsGemsTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODVCLI ******************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsPedidoDvCliTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDO ***********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsPedidoTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODV *********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsPedidoDvTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* ECF **************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsEcfTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* GEMS *************************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsGems "
            SQL = SQL + " SELECT * FROM LivPisCofinsGemsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODVCLI ******************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsPedidoDvCli "
            SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvCliTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDO ***********************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsPedido "
            SQL = SQL + " SELECT * FROM LivPisCofinsPedidoTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODV *********************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsPedidoDv "
            SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* ECF **************************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsEcf "
            SQL = SQL + " SELECT * FROM LivPisCofinsEcfTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* GEMSICMS *********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsGemsIcmsTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODVCLIICMS **************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsPedidoDvCliIcmsTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDOICMS *******************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsPedidoIcmsTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODVICMS *****************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsPedidoDvIcmsTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* ECFICMS **********************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE LivPisCofinsEcfIcmsTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* GEMSICMS *********************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsGemsIcms "
            SQL = SQL + " SELECT * FROM LivPisCofinsGemsIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODVCLIICMS **************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsPedidoDvCliIcms "
            SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvCliIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDOICMS *******************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsPedidoIcms "
            SQL = SQL + " SELECT * FROM LivPisCofinsPedidoIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* PEDIDODV *********************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsPedidoDvIcms "
            SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* ECFICMS **********************************************************************
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofinsEcfIcms "
            SQL = SQL + " SELECT * FROM LivPisCofinsEcfIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivPisCofins SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** GEMS *************************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsGems "
        SQL = SQL + " SELECT * FROM LivPisCofinsGemsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        '************************************************************************************************************************
        '***************************************** PEDIDODVCLI ******************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsPedidoDvCli "
        SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvCliTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PEDIDO ***********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsPedido "
        SQL = SQL + " SELECT * FROM LivPisCofinsPedidoTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PEDIDODV *********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsPedidoDv "
        SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ECFICMS **********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsEcf "
        SQL = SQL + " SELECT * FROM LivPisCofinsEcfTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** GEMSICMS *********************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsGemsIcms "
        SQL = SQL + " SELECT * FROM LivPisCofinsGemsIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        '************************************************************************************************************************
        '***************************************** PEDIDODVCLIICMS **************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsPedidoDvCliIcms "
        SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvCliIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PEDIDOICMS *******************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsPedidoIcms "
        SQL = SQL + " SELECT * FROM LivPisCofinsPedidoIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PEDIDODVICMS *****************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsPedidoDvIcms "
        SQL = SQL + " SELECT * FROM LivPisCofinsPedidoDvIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ECFICMSCMS *******************************************************************
        '************************************************************************************************************************
        SQL = "INSERT INTO LivPisCofinsEcfIcms "
        SQL = SQL + " SELECT * FROM LivPisCofinsEcfIcmsTmp WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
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
    LblPisTot.Caption = ""
    LblCofinsTot.Caption = ""
    '****************************************************************************************************************************
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    LblEmpresaDescricao.Caption = ""
    LblTab.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    '****************************************************************************************************************************
    If Opcao <> "C" Then TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    ScrollGems = 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivPisCofinsGemsTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsGems.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivPisCofinsGems.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridGems.DataSource = TblGridLivPisCofinsGems
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLI ******************************************************************
    '****************************************************************************************************************************
    ScrollPedidoDvCli = 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivPisCofinsPedidoDvCliTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsPedidoDvCli.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivPisCofinsPedidoDvCli.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPedidoDvCli.DataSource = TblGridLivPisCofinsPedidoDvCli
    '****************************************************************************************************************************
    '********************************************* PEDIDO ***********************************************************************
    '****************************************************************************************************************************
    ScrollPedido = 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivPisCofinsPedidoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsPedido.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivPisCofinsPedido.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPedido.DataSource = TblGridLivPisCofinsPedido
    '****************************************************************************************************************************
    '********************************************* PEDIDODV *********************************************************************
    '****************************************************************************************************************************
    ScrollPedidoDv = 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivPisCofinsPedidoDvTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsPedidoDv.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivPisCofinsPedidoDv.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPedidoDv.DataSource = TblGridLivPisCofinsPedidoDv
    '****************************************************************************************************************************
    '********************************************* ECF **************************************************************************
    '****************************************************************************************************************************
    ScrollEcf = 0
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivPisCofinsEcfTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsEcf.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivPisCofinsEcf.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridEcf.DataSource = TblGridLivPisCofinsEcf
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollGems.Min = 0
    ScrollGems.Value = 0
    ScrollGems.Max = 0
    For A = 0 To 5
        ScrollGems.Max = ScrollGems.Max + DBGridGems.Columns(A).Width
        PosL = PosL + DBGridGems.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraGemsPrincipal.Caption = ""
    FraGems.Caption = ""
    FraGemsBase.Caption = ""
    FraGemsNavega.Caption = ""
    FraGemsBase.BorderStyle = 0
    FraGemsNavega.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridGems.Left = 100
    DBGridGems.Top = 50
    DBGridGems.Height = 2100
    DBGridGems.Width = PosL
    '****************************************************************************************************************************
    FraGems.Left = 100
    FraGems.Top = 150
    FraGems.Height = 2800
    FraGems.Width = 10300
    '****************************************************************************************************************************
    FraGemsBase.Left = 500
    FraGemsBase.Top = 120
    FraGemsBase.Height = 2100
    FraGemsBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraGemsNavega.Left = 0
    FraGemsNavega.Top = 0
    FraGemsNavega.Height = 2100
    FraGemsNavega.Width = PosL + 200
    '****************************************************************************************************************************
    CmdGemsFirst.Left = 100
    CmdGemsFirst.Top = 500
    CmdGemsFirst.Height = 300
    CmdGemsFirst.Width = 300
    '****************************************************************************************************************************
    CmdGemsPrevious.Left = 100
    CmdGemsPrevious.Top = 800
    CmdGemsPrevious.Height = 300
    CmdGemsPrevious.Width = 300
    '****************************************************************************************************************************
    CmdGemsNext.Left = 100
    CmdGemsNext.Top = 1100
    CmdGemsNext.Height = 300
    CmdGemsNext.Width = 300
    '****************************************************************************************************************************
    CmdGemsLast.Left = 100
    CmdGemsLast.Top = 1400
    CmdGemsLast.Height = 300
    CmdGemsLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLI ******************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollPedidoDvCli.Min = 0
    ScrollPedidoDvCli.Value = 0
    ScrollPedidoDvCli.Max = 0
    For A = 0 To 10
        ScrollPedidoDvCli.Max = ScrollPedidoDvCli.Max + DBGridPedidoDvCli.Columns(A).Width
        PosL = PosL + DBGridPedidoDvCli.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraPedidoDvCliPrincipal.Caption = ""
    FraPedidoDvCli.Caption = ""
    FraPedidoDvCliBase.Caption = ""
    FraPedidoDvCliNavega.Caption = ""
    FraPedidoDvCliBase.BorderStyle = 0
    FraPedidoDvCliNavega.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridPedidoDvCli.Left = 100
    DBGridPedidoDvCli.Top = 50
    DBGridPedidoDvCli.Height = 2100
    DBGridPedidoDvCli.Width = PosL
    '****************************************************************************************************************************
    FraPedidoDvCli.Left = 100
    FraPedidoDvCli.Top = 150
    FraPedidoDvCli.Height = 2800
    FraPedidoDvCli.Width = 10300
    '****************************************************************************************************************************
    FraPedidoDvCliBase.Left = 500
    FraPedidoDvCliBase.Top = 120
    FraPedidoDvCliBase.Height = 2100
    FraPedidoDvCliBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraPedidoDvCliNavega.Left = 0
    FraPedidoDvCliNavega.Top = 0
    FraPedidoDvCliNavega.Height = 2100
    FraPedidoDvCliNavega.Width = PosL + 200
    '****************************************************************************************************************************
    CmdPedidoDvCliFirst.Left = 100
    CmdPedidoDvCliFirst.Top = 500
    CmdPedidoDvCliFirst.Height = 300
    CmdPedidoDvCliFirst.Width = 300
    '****************************************************************************************************************************
    CmdPedidoDvCliPrevious.Left = 100
    CmdPedidoDvCliPrevious.Top = 800
    CmdPedidoDvCliPrevious.Height = 300
    CmdPedidoDvCliPrevious.Width = 300
    '****************************************************************************************************************************
    CmdPedidoDvCliNext.Left = 100
    CmdPedidoDvCliNext.Top = 1100
    CmdPedidoDvCliNext.Height = 300
    CmdPedidoDvCliNext.Width = 300
    '****************************************************************************************************************************
    CmdPedidoDvCliLast.Left = 100
    CmdPedidoDvCliLast.Top = 1400
    CmdPedidoDvCliLast.Height = 300
    CmdPedidoDvCliLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PEDIDO ***********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollPedido.Min = 0
    ScrollPedido.Value = 0
    ScrollPedido.Max = 0
    For A = 0 To 5
        ScrollPedido.Max = ScrollPedido.Max + DBGridPedido.Columns(A).Width
        PosL = PosL + DBGridPedido.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraPedidoPrincipal.Caption = ""
    FraPedido.Caption = ""
    FraPedidoBase.Caption = ""
    FraPedidoNavega.Caption = ""
    FraPedidoBase.BorderStyle = 0
    FraPedidoNavega.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridPedido.Left = 100
    DBGridPedido.Top = 50
    DBGridPedido.Height = 2100
    DBGridPedido.Width = PosL
    '****************************************************************************************************************************
    FraPedido.Left = 100
    FraPedido.Top = 150
    FraPedido.Height = 2800
    FraPedido.Width = 10300
    '****************************************************************************************************************************
    FraPedidoBase.Left = 500
    FraPedidoBase.Top = 120
    FraPedidoBase.Height = 2100
    FraPedidoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraPedidoNavega.Left = 0
    FraPedidoNavega.Top = 0
    FraPedidoNavega.Height = 2100
    FraPedidoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    CmdPedidoFirst.Left = 100
    CmdPedidoFirst.Top = 500
    CmdPedidoFirst.Height = 300
    CmdPedidoFirst.Width = 300
    '****************************************************************************************************************************
    CmdPedidoPrevious.Left = 100
    CmdPedidoPrevious.Top = 800
    CmdPedidoPrevious.Height = 300
    CmdPedidoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdPedidoNext.Left = 100
    CmdPedidoNext.Top = 1100
    CmdPedidoNext.Height = 300
    CmdPedidoNext.Width = 300
    '****************************************************************************************************************************
    CmdPedidoLast.Left = 100
    CmdPedidoLast.Top = 1400
    CmdPedidoLast.Height = 300
    CmdPedidoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PEDIDODV *********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollPedidoDv.Min = 0
    ScrollPedidoDv.Value = 0
    ScrollPedidoDv.Max = 0
    For A = 0 To 5
        ScrollPedidoDv.Max = ScrollPedidoDv.Max + DBGridPedidoDv.Columns(A).Width
        PosL = PosL + DBGridPedidoDv.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraPedidoDvPrincipal.Caption = ""
    FraPedidoDv.Caption = ""
    FraPedidoDvBase.Caption = ""
    FraPedidoDvNavega.Caption = ""
    FraPedidoDvBase.BorderStyle = 0
    FraPedidoDvNavega.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridPedidoDv.Left = 100
    DBGridPedidoDv.Top = 50
    DBGridPedidoDv.Height = 2100
    DBGridPedidoDv.Width = PosL
    '****************************************************************************************************************************
    FraPedidoDv.Left = 100
    FraPedidoDv.Top = 150
    FraPedidoDv.Height = 2800
    FraPedidoDv.Width = 10300
    '****************************************************************************************************************************
    FraPedidoDvBase.Left = 500
    FraPedidoDvBase.Top = 120
    FraPedidoDvBase.Height = 2100
    FraPedidoDvBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraPedidoDvNavega.Left = 0
    FraPedidoDvNavega.Top = 0
    FraPedidoDvNavega.Height = 2100
    FraPedidoDvNavega.Width = PosL + 200
    '****************************************************************************************************************************
    CmdPedidoDvFirst.Left = 100
    CmdPedidoDvFirst.Top = 500
    CmdPedidoDvFirst.Height = 300
    CmdPedidoDvFirst.Width = 300
    '****************************************************************************************************************************
    CmdPedidoDvPrevious.Left = 100
    CmdPedidoDvPrevious.Top = 800
    CmdPedidoDvPrevious.Height = 300
    CmdPedidoDvPrevious.Width = 300
    '****************************************************************************************************************************
    CmdPedidoDvNext.Left = 100
    CmdPedidoDvNext.Top = 1100
    CmdPedidoDvNext.Height = 300
    CmdPedidoDvNext.Width = 300
    '****************************************************************************************************************************
    CmdPedidoDvLast.Left = 100
    CmdPedidoDvLast.Top = 1400
    CmdPedidoDvLast.Height = 300
    CmdPedidoDvLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* ECF **************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollEcf.Min = 0
    ScrollEcf.Value = 0
    ScrollEcf.Max = 0
    For A = 0 To 5
        ScrollEcf.Max = ScrollEcf.Max + DBGridEcf.Columns(A).Width
        PosL = PosL + DBGridEcf.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraEcfPrincipal.Caption = ""
    FraEcf.Caption = ""
    FraEcfBase.Caption = ""
    FraEcfNavega.Caption = ""
    FraEcfBase.BorderStyle = 0
    FraEcfNavega.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridEcf.Left = 100
    DBGridEcf.Top = 50
    DBGridEcf.Height = 2100
    DBGridEcf.Width = PosL
    '****************************************************************************************************************************
    FraEcf.Left = 100
    FraEcf.Top = 150
    FraEcf.Height = 2800
    FraEcf.Width = 10300
    '****************************************************************************************************************************
    FraEcfBase.Left = 500
    FraEcfBase.Top = 120
    FraEcfBase.Height = 2100
    FraEcfBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraEcfNavega.Left = 0
    FraEcfNavega.Top = 0
    FraEcfNavega.Height = 2100
    FraEcfNavega.Width = PosL + 200
    '****************************************************************************************************************************
    CmdEcfFirst.Left = 100
    CmdEcfFirst.Top = 500
    CmdEcfFirst.Height = 300
    CmdEcfFirst.Width = 300
    '****************************************************************************************************************************
    CmdEcfPrevious.Left = 100
    CmdEcfPrevious.Top = 800
    CmdEcfPrevious.Height = 300
    CmdEcfPrevious.Width = 300
    '****************************************************************************************************************************
    CmdEcfNext.Left = 100
    CmdEcfNext.Top = 1100
    CmdEcfNext.Height = 300
    CmdEcfNext.Width = 300
    '****************************************************************************************************************************
    CmdEcfLast.Left = 100
    CmdEcfLast.Top = 1400
    CmdEcfLast.Height = 300
    CmdEcfLast.Width = 300
 End Sub
Private Sub ScrollGems_Change()
    '****************************************************************************************************************************
    '********************************************* GEMS *************************************************************************
    '****************************************************************************************************************************
    FraGemsNavega.Left = -ScrollGems.Value
End Sub
Private Sub ScrollPedidoDvCli_Change()
    '****************************************************************************************************************************
    '********************************************* PEDIDODVCLI ******************************************************************
    '****************************************************************************************************************************
    FraPedidoDvCliNavega.Left = -ScrollPedidoDvCli.Value
End Sub
Private Sub ScrollPedido_Change()
    '****************************************************************************************************************************
    '********************************************* PEDIDO ***********************************************************************
    '****************************************************************************************************************************
    FraPedidoNavega.Left = -ScrollPedido.Value
End Sub
Private Sub ScrollPedidoDv_Change()
    '****************************************************************************************************************************
    '********************************************* PEDIDODV *********************************************************************
    '****************************************************************************************************************************
    FraPedidoDvNavega.Left = -ScrollPedidoDv.Value
End Sub
Private Sub ScrollEcf_Change()
    '****************************************************************************************************************************
    '********************************************* ECF **************************************************************************
    '****************************************************************************************************************************
    FraEcfNavega.Left = -ScrollEcf.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    SQL = "SELECT "
    SQL = SQL + " SUM(PisBase) AS PisBase, " + Chr(13)
    SQL = SQL + " SUM(PisImposto) AS PisImposto, " + Chr(13)
    SQL = SQL + " SUM(CofinsBase) AS CofinsBase, " + Chr(13)
    SQL = SQL + " SUM(CofinsImposto) AS CofinsImposto" + Chr(13)
    If TabNavegacao.Tab = 0 Then SQL = SQL + " FROM LivPisCofinsGemsTmp": LblTab.Caption = "COMPRAS E DESPESAS": LblTab.ForeColor = &H8000&
    If TabNavegacao.Tab = 1 Then SQL = SQL + " FROM LivPisCofinsPedidoDvCliTmp": LblTab.Caption = "DEVOLUÇÕES DE CLIENTES": LblTab.ForeColor = &H8000&
    If TabNavegacao.Tab = 2 Then SQL = SQL + " FROM LivPisCofinsPedidoTmp": LblTab.Caption = "SAÍDAS BASE FATURAMENTO": LblTab.ForeColor = &H8000&
    If TabNavegacao.Tab = 3 Then SQL = SQL + " FROM LivPisCofinsPedidoDvTmp": LblTab.Caption = "DEVOLUÇÃO A FORNECEDORES": LblTab.ForeColor = &H8000&
    If TabNavegacao.Tab = 4 Then SQL = SQL + " FROM LivPisCofinsEcfTmp": LblTab.Caption = "VENDAS ECF": LblTab.ForeColor = &H8000&
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblPisTot.Caption = "Base:" + MFormat(TblCons("PisBase"), "999999999#,##") + " Imp:" + MFormat(TblCons("PisImposto"), "9999999#,##")
    LblCofinsTot.Caption = "Base:" + MFormat(TblCons("CofinsBase"), "999999999#,##") + " Imp:" + MFormat(TblCons("CofinsImposto"), "9999999#,##")
    Set TblCons = Nothing
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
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
        FrmLivPis.Show
       'FrmLivRelPisCofins.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivPisCofins.Show
    End If
    If Button.Key = "CmdImportar" Then
        Desativa_Botao
        LblImpEmpresa.Caption = "EMPRESA : " + TblWorkEmp("Empresa")
        Importar
    End If
    If Button.Key = "CmdCfop" Then
        Desativa_Botao
        CfopFiltro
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
Private Sub CmdOkEfetivar_Click()
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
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
    On Error Resume Next
    TblLivPisCofins.MoveFirst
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
    If TblLivPisCofins.BOF Then Exit Sub
    TblLivPisCofins.MovePrevious
    If TblLivPisCofins.BOF Then Exit Sub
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
    If TblLivPisCofins.EOF Then Exit Sub
    TblLivPisCofins.MoveNext
    If TblLivPisCofins.EOF Then Exit Sub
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
    TblLivPisCofins.MoveLast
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
    Navega.SelStart = TblLivPisCofins.AbsolutePosition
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
    On Error Resume Next
    TblLivPisCofins.MoveFirst
    TblLivPisCofins.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    PerMin = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = TxtPerMin: Mascara: DataIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: PerMax = MascRet
    '****************************************************************************************************************************
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivPisCofins"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Data BETWEEN " + MSqlDat(PerMin) + " AND " + MSqlDat(PerMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivPisCofins"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Data BETWEEN " + MSqlDat(PerMin) + " AND " + MSqlDat(PerMax) + " ORDER BY Registro"
    Set TblLivPisCofins = AbreTabela.SqlSELECT(SQL)
    On Error Resume Next
    TblLivPisCofins.MoveFirst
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
    '****************************************************************************************************************************
    PerMin = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = TxtPerMin: Mascara: DataIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: PerMax = MascRet
    '****************************************************************************************************************************
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivPisCofins"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Data BETWEEN " + MSqlDat(PerMin) + " AND " + MSqlDat(PerMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivPisCofins"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND Data BETWEEN " + MSqlDat(PerMin) + " AND " + MSqlDat(PerMax) + "  ORDER BY Data"
    Set TblLivPisCofins = AbreTabela.SqlSELECT(SQL)
    On Error Resume Next
    TblLivPisCofins.MoveFirst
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
    If Opcao = "" Then Exit Sub
    If TxtRegistro = "" Then
        NovoRegistro
        TxtRegistro = Registro
    End If
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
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
        FrmGridLivPisCofins.Show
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
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    TxtEmpresa = TblWorkEmp("Empresa")
    DescricaoEmpresa
    If Opcao = "I" Then
        TxtData = CStr(TblWorkEmp("Data"))
    End If
    SQL = "SELECT Registro FROM LivPisCofins WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivPisCofins = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivPisCofins.EOF) Then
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
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub NovoRegistro()
    SQL = "SELECT Max(Registro) AS Registro FROM LivPisCofins"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivPisPisCofins = AbreTabela.SqlSELECT(SQL)
    If Opcao = "I" Or Incluir = True Then
        If IsNull(TblLivPisPisCofins("Registro")) Then
            NewRegistro = TblWorkEmp("Empresa") + "00000001"
        Else
            NewRegistro = CStr(Val(TblLivPisPisCofins("Registro")) + 1)
        End If
    Else
        If IsNull(TblLivPisPisCofins("Registro")) Then
            NewRegistro = TblWorkEmp("Empresa") + "00000000"
        Else
            NewRegistro = CStr(Val(TblLivPisPisCofins("Registro")))
        End If
    End If
    MascTip = "##########": MascCpo = NewRegistro: Mascara: Registro = MascRet
    Incluir = False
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
        'FrmGridEmpresa.Show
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
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 0: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** GEMS *************************************************************************
'*********************************************************************************************************************************
Private Sub DisplayGems()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivPisCofinsGemsTmp.Gems As " + DBGridGems.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsGemsTmp.PisBase As " + DBGridGems.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsGemsTmp.PisImposto As " + DBGridGems.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsGemsTmp.CofinsBase As " + DBGridGems.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsGemsTmp.CofinsImposto As " + DBGridGems.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsGemsTmp.ValorContabil As " + DBGridGems.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivPisCofinsGemsTmp"
    SQL = SQL + " ORDER BY LivPisCofinsGemsTmp.Gems"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsGems.Close
    On Error GoTo 0
    TblGridLivPisCofinsGems.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridGems.DataSource = TblGridLivPisCofinsGems
    If Not (TblGridLivPisCofinsGems.EOF) Then TblGridLivPisCofinsGems.MoveLast
End Sub
Private Sub CmdGemsFirst_Click()
    If Not (TblGridLivPisCofinsGems.EOF) Then TblGridLivPisCofinsGems.MoveFirst
    CmdGemsFirst.SetFocus
End Sub
Private Sub CmdGemsPrevious_Click()
    If Not TblGridLivPisCofinsGems.BOF Then TblGridLivPisCofinsGems.MovePrevious
    If DBGridGems.Row < 0 Then TblGridLivPisCofinsGems.MoveFirst
    CmdGemsPrevious.SetFocus
End Sub
Private Sub CmdGemsNext_Click()
    If Not TblGridLivPisCofinsGems.EOF Then TblGridLivPisCofinsGems.MoveNext
    If DBGridGems.Row < 0 Then TblGridLivPisCofinsGems.MoveLast
    CmdGemsNext.SetFocus
End Sub
Private Sub CmdGemsLast_Click()
    If Not (TblGridLivPisCofinsGems.EOF) Then TblGridLivPisCofinsGems.MoveLast
    CmdGemsLast.SetFocus
End Sub
'*********************************************************************************************************************************
'************************************************** PEDIDODVCLI ******************************************************************
'*********************************************************************************************************************************
Private Sub DisplayPedidoDvCli()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvCliTmp.Pedido As " + DBGridPedidoDv.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvCliTmp.PisBase As " + DBGridPedidoDv.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvCliTmp.PisImposto As " + DBGridPedidoDv.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvCliTmp.CofinsBase As " + DBGridPedidoDv.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvCliTmp.CofinsImposto As " + DBGridPedidoDv.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvCliTmp.ValorContabil As " + DBGridPedidoDv.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvCliTmp"
    SQL = SQL + " ORDER BY LivPisCofinsPedidoDvCliTmp.Pedido"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsPedidoDvCli.Close
    On Error GoTo 0
    TblGridLivPisCofinsPedidoDvCli.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPedidoDvCli.DataSource = TblGridLivPisCofinsPedidoDvCli
    If Not (TblGridLivPisCofinsPedidoDvCli.EOF) Then TblGridLivPisCofinsPedidoDvCli.MoveLast
End Sub
Private Sub CmdPedidoDvCliFirst_Click()
    If Not (TblGridLivPisCofinsPedidoDvCli.EOF) Then TblGridLivPisCofinsPedidoDvCli.MoveFirst
    CmdPedidoDvCliFirst.SetFocus
End Sub
Private Sub CmdPedidoDvCliPrevious_Click()
    If Not TblGridLivPisCofinsPedidoDvCli.BOF Then TblGridLivPisCofinsPedidoDvCli.MovePrevious
    If DBGridPedidoDvCli.Row < 0 Then TblGridLivPisCofinsPedidoDvCli.MoveFirst
    CmdPedidoDvCliPrevious.SetFocus
End Sub
Private Sub CmdPedidoDvCliNext_Click()
    If Not TblGridLivPisCofinsPedidoDvCli.EOF Then TblGridLivPisCofinsPedidoDvCli.MoveNext
    If DBGridPedidoDvCli.Row < 0 Then TblGridLivPisCofinsPedidoDvCli.MoveLast
    CmdPedidoDvCliNext.SetFocus
End Sub
Private Sub CmdPedidoDvCliLast_Click()
    If Not (TblGridLivPisCofinsPedidoDvCli.EOF) Then TblGridLivPisCofinsPedidoDvCli.MoveLast
    CmdPedidoDvCliLast.SetFocus
End Sub
'*********************************************************************************************************************************
'************************************************** PEDIDO ***********************************************************************
'*********************************************************************************************************************************
Private Sub DisplayPedido()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoTmp.Pedido As " + DBGridPedido.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoTmp.PisBase As " + DBGridPedido.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoTmp.PisImposto As " + DBGridPedido.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoTmp.CofinsBase As " + DBGridPedido.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoTmp.CofinsImposto As " + DBGridPedido.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoTmp.ValorContabil As " + DBGridPedido.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoTmp"
    SQL = SQL + " ORDER BY LivPisCofinsPedidoTmp.Pedido"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsPedido.Close
    On Error GoTo 0
    TblGridLivPisCofinsPedido.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPedido.DataSource = TblGridLivPisCofinsPedido
    If Not (TblGridLivPisCofinsPedido.EOF) Then TblGridLivPisCofinsPedido.MoveLast
End Sub
Private Sub CmdPedidoFirst_Click()
    If Not (TblGridLivPisCofinsPedido.EOF) Then TblGridLivPisCofinsPedido.MoveFirst
    CmdPedidoFirst.SetFocus
End Sub
Private Sub CmdPedidoPrevious_Click()
    If Not TblGridLivPisCofinsPedido.BOF Then TblGridLivPisCofinsPedido.MovePrevious
    If DBGridPedido.Row < 0 Then TblGridLivPisCofinsPedido.MoveFirst
    CmdPedidoPrevious.SetFocus
End Sub
Private Sub CmdPedidoNext_Click()
    If Not TblGridLivPisCofinsPedido.EOF Then TblGridLivPisCofinsPedido.MoveNext
    If DBGridPedido.Row < 0 Then TblGridLivPisCofinsPedido.MoveLast
    CmdPedidoNext.SetFocus
End Sub
Private Sub CmdPedidoLast_Click()
    If Not (TblGridLivPisCofinsPedido.EOF) Then TblGridLivPisCofinsPedido.MoveLast
    CmdPedidoLast.SetFocus
End Sub
'*********************************************************************************************************************************
'************************************************** PEDIDODV *********************************************************************
'*********************************************************************************************************************************
Private Sub DisplayPedidoDv()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvTmp.Pedido As " + DBGridPedidoDv.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvTmp.PisBase As " + DBGridPedidoDv.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvTmp.PisImposto As " + DBGridPedidoDv.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvTmp.CofinsBase As " + DBGridPedidoDv.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvTmp.CofinsImposto As " + DBGridPedidoDv.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvTmp.ValorContabil As " + DBGridPedidoDv.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivPisCofinsPedidoDvTmp"
    SQL = SQL + " ORDER BY LivPisCofinsPedidoDvTmp.Pedido"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsPedidoDv.Close
    On Error GoTo 0
    TblGridLivPisCofinsPedidoDv.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPedidoDv.DataSource = TblGridLivPisCofinsPedidoDv
    If Not (TblGridLivPisCofinsPedidoDv.EOF) Then TblGridLivPisCofinsPedidoDv.MoveLast
End Sub
Private Sub CmdPedidoDvFirst_Click()
    If Not (TblGridLivPisCofinsPedidoDv.EOF) Then TblGridLivPisCofinsPedidoDv.MoveFirst
    CmdPedidoDvFirst.SetFocus
End Sub
Private Sub CmdPedidoDvPrevious_Click()
    If Not TblGridLivPisCofinsPedidoDv.BOF Then TblGridLivPisCofinsPedidoDv.MovePrevious
    If DBGridPedidoDv.Row < 0 Then TblGridLivPisCofinsPedidoDv.MoveFirst
    CmdPedidoDvPrevious.SetFocus
End Sub
Private Sub CmdPedidoDvNext_Click()
    If Not TblGridLivPisCofinsPedidoDv.EOF Then TblGridLivPisCofinsPedidoDv.MoveNext
    If DBGridPedidoDv.Row < 0 Then TblGridLivPisCofinsPedidoDv.MoveLast
    CmdPedidoDvNext.SetFocus
End Sub
Private Sub CmdPedidoDvLast_Click()
    If Not (TblGridLivPisCofinsPedidoDv.EOF) Then TblGridLivPisCofinsPedidoDv.MoveLast
    CmdPedidoDvLast.SetFocus
End Sub
'*********************************************************************************************************************************
'************************************************** ECF **************************************************************************
'*********************************************************************************************************************************
Private Sub DisplayEcf()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivPisCofinsEcfTmp.Ecf As " + DBGridEcf.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsEcfTmp.PisBase As " + DBGridEcf.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsEcfTmp.PisImposto As " + DBGridEcf.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsEcfTmp.CofinsBase As " + DBGridEcf.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsEcfTmp.CofinsImposto As " + DBGridEcf.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivPisCofinsEcfTmp.ValorContabil As " + DBGridEcf.Columns(5).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivPisCofinsEcfTmp"
    SQL = SQL + " ORDER BY LivPisCofinsEcfTmp.Ecf"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivPisCofinsEcf.Close
    On Error GoTo 0
    TblGridLivPisCofinsEcf.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridEcf.DataSource = TblGridLivPisCofinsEcf
    If Not (TblGridLivPisCofinsEcf.EOF) Then TblGridLivPisCofinsEcf.MoveLast
End Sub
Private Sub CmdEcfFirst_Click()
    If Not (TblGridLivPisCofinsEcf.EOF) Then TblGridLivPisCofinsEcf.MoveFirst
    CmdEcfFirst.SetFocus
End Sub
Private Sub CmdEcfPrevious_Click()
    If Not TblGridLivPisCofinsEcf.BOF Then TblGridLivPisCofinsEcf.MovePrevious
    If DBGridEcf.Row < 0 Then TblGridLivPisCofinsEcf.MoveFirst
    CmdEcfPrevious.SetFocus
End Sub
Private Sub CmdEcfNext_Click()
    If Not TblGridLivPisCofinsEcf.EOF Then TblGridLivPisCofinsEcf.MoveNext
    If DBGridEcf.Row < 0 Then TblGridLivPisCofinsEcf.MoveLast
    CmdEcfNext.SetFocus
End Sub
Private Sub CmdEcfLast_Click()
    If Not (TblGridLivPisCofinsEcf.EOF) Then TblGridLivPisCofinsEcf.MoveLast
    CmdEcfLast.SetFocus
End Sub
Private Sub Importar()
    Desativa_Botao
    FraImportar.Visible = True
    CmdImportarCancel.SetFocus
    Screen.MousePointer = 0
End Sub
Private Sub CmdImportarCancel_Click()
    Limpa_Campos
    Ativa_Botao
    FraImportar.Visible = False
End Sub
Private Sub CmdImportarOk_Click()
    '****************************************************************************************************************************
    Transfer = "": Me.Hide
    FrmSelDataPeriodo.Show 1
    DoEvents
    If Transfer = "" Then Exit Sub
    '****************************************************************************************************************************
    CmdImportarOk.Enabled = False
    CmdImportarCancel.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = Left(Transfer, 10): Mascara: DtIni = MascRet: DtIniSql = MascRetSql
    MascTip = "##/##/####": MascCpo = Right(Transfer, 10): Mascara: DtFin = MascRet: DtFinSql = MascRetSql
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Me.Caption = MMsn("Verificando Registros Base ...", 2)
    '****************************************************************************************************************************
    DataBase = DtIni
    '****************************************************************************************************************************
    While Not (CDate(DataBase) > CDate(DtFin))
        SQL = "SELECT Registro FROM LivPisCofins"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND Data = " + MSqlDat(DataBase)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Registro = TblCons("Registro")
        Else
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "SELECT Max(Registro) AS Registro FROM LivPisCofins"
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons("Registro")) Then
                Registro = TblWorkEmp("Empresa") + "00000000"
            Else
                Registro = CStr(Val(TblCons("Registro")))
            End If
            '********************************************************************************************************************
             MascTip = "##########": MascCpo = Registro + 1: Mascara: Registro = MascRet
            '********************************************************************************************************************
            SQL = "INSERT INTO LivPisCofins(Registro,Empresa,Data)" + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlDat(DataBase) + ")"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        Set TblCons = Nothing
        DataBase = Format(CDate(DataBase) + 1, "DD/MM/YYYY")
    Wend
    If ChkTipo(0).Value = 1 Then
        CarregaCompras
    End If
    If ChkTipo(1).Value = 1 Then
        CarregaDevolucoesCliente
    End If
    If ChkTipo(2).Value = 1 Then
        CarregaPedidos
    End If
    If ChkTipo(3).Value = 1 Then
        CarregaDevolucoesFornecedores
    End If
    If ChkTipo(4).Value = 1 Then
        CarregaEcf
    End If
    Set TblConsEcf = Nothing
    '****************************************************************************************************************************
    Xtermometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CmdImportarOk.Enabled = True
    CmdImportarCancel.Enabled = True
    '****************************************************************************************************************************
    Limpa_Campos
    Ativa_Botao
    FraImportar.Visible = False
End Sub
Private Sub CarregaCompras()
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = True
        
        Dim ChaveSuperus As Long
        '************************************************************************************************************************
        'C O M P R A S
        '************************************************************************************************************************
        Me.Caption = MMsn("Excluindo Registros das GEMS de Compras do Período ...", 2)
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsGems WHERE Registro IN(SELECT Registro FROM LivPisCofins WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND  Data BETWEEN " + DtIniSql + " AND " + DtFinSql + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = MMsn("Selecionando GEMS de Compras Com Produtos...", 2)
        '************************************************************************************************************************
        SQL = " SELECT Registro ," + Chr(13)
        SQL = SQL + " Data " + Chr(13)
        SQL = SQL + ", Documento " + Chr(13)
        SQL = SQL + ", SUBSTR(RegFiscal,3) As ChaveSuperus " + Chr(13)
        SQL = SQL + " FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + DtIniSql + " AND " + DtFinSql + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   TipoGems IN (" + MSqlStr("1") + ")" + Chr(13)
        SQL = SQL + " AND   Cfop IN (SELECT Cfop FROM LivPisCofinsCfop)" + Chr(13)
        SQL = SQL + " AND   Cfop < " + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND   Cfop NOT IN ('1201','2201','3201','1202','2202','3202')" + Chr(13)
        SQL = SQL + " AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
        SQL = SQL + " AND   DocumentoEmitente IN (SELECT Codigo FROM CadFornecedor WHERE CreditoPis IS NOT NULL)" + Chr(13)
       'SQL = SQL + " AND Registro = '04002751'"    ' << PARA TESTAR DESMARQUE
        SQL = SQL + " ORDER BY Registro"
        '************************************************************************************************************************
        Xtermometro.Min = 0
        Xtermometro.Value = 0
        Xtermometro.Max = PSqlCount(SQL)
        Xtermometro.Visible = True
        '************************************************************************************************************************
        Set TblConsGems = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsGems.EOF) Then
            TblConsGems.MoveFirst
            While Not (TblConsGems.EOF)
                ChaveSuperus = IIf(IsNull(TblConsGems("ChaveSuperus")), 0, TblConsGems("ChaveSuperus"))
               '****************************************************************************************************************
               'SQL = " SELECT " + Chr(13)
               'SQL = SQL + " G.Data AS Data," + Chr(13)
               'SQL = SQL + " G.BasePis AS BasePis," + Chr(13)
               'SQL = SQL + " G.ValorPis AS ValorPis," + Chr(13)
               'SQL = SQL + " G.BaseCofins AS BaseCofins," + Chr(13)
               'SQL = SQL + " G.ValorCofins AS ValorCofins," + Chr(13)
               'SQL = SQL + " G.ValorContabil AS ValorContabil" + Chr(13)
               'SQL = SQL + " FROM  EstGems G" + Chr(13)
               'SQL = SQL + " WHERE G.Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
               '****************************************************************************************************************
                SQL = "  SELECT" + Chr(13)
                SQL = SQL + "  G.Data AS Data," + Chr(13)
                SQL = SQL + "  G.BasePis AS BasePis," + Chr(13)
'Alterado em : 26/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.PisBase * I.AliquotaPis/100) AS ValorPis," + Chr(13)
                SQL = SQL + "  SUM(I.Pis) AS ValorPis," + Chr(13)
                SQL = SQL + "  G.BaseCofins AS BaseCofins," + Chr(13)
'Alterado em : 26/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.CofinsBase * I.AliquotaCofins/100) AS ValorCofins," + Chr(13)
                SQL = SQL + "  SUM(I.Cofins) AS ValorCofins," + Chr(13)
                SQL = SQL + "  G.ValorContabil AS ValorContabil" + Chr(13)
                SQL = SQL + "  FROM EstGems G,EstGemsItem I" + Chr(13)
                SQL = SQL + "  WHERE G.Registro = " + MSqlStr(TblConsGems("Registro")) + Chr(13)
                SQL = SQL + "  AND G.Registro = I.Registro" + Chr(13)
                SQL = SQL + "  GROUP BY G.Data, G.BasePis, G.BaseCofins,G.ValorContabil" + Chr(13)
                '*************************************************************************************************************
                Set TblConsBase = AbreTabela.SqlSELECT(SQL)
                '*************************************************************************************************************
                If TblConsBase.EOF = True Then
                    MsgBox " Documento:" + " " + CStr(TblConsGems("Documento")) + " " + "Data:" + CStr(TblConsGems("Data")) + " " + " Chave Registro:" + " " + CStr(ChaveSuperus) + " Sem Itens, Verifique!", vbInformation, "Atenção !!!"
                    GoTo 100
                End If
                '*************************************************************************************************************
                Data = TblConsBase("Data")
                BasePis = TblConsBase("BasePis")
                BaseCofins = TblConsBase("BaseCoFins")
                ValorPis = TblConsBase("ValorPis")
                ValorCofins = TblConsBase("ValorCofins")
                ValorContabil = MVal(TblConsBase("ValorContabil"))
                Set TblConsBase = Nothing
                '*************************************************************************************************************
                SQL = " SELECT Registro FROM LivPisCofins" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND   Data = " + MSqlDat(Data)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   Registro = TblCons("Registro")
                Else
                   NovoRegistro
                End If
                '****************************************************************************************************************
                Xtermometro.Value = Xtermometro.Value + 1: DoEvents
                LblMens.Caption = "GEMS : " + TblConsGems("Registro") + "  REGISTRO : " + Registro
                DoEvents
                '*********************************************************************************************************
                SQL = "INSERT INTO LivPisCofinsGems (" + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Gems ," + Chr(13)
                SQL = SQL + " PisBase ," + Chr(13)
                SQL = SQL + " PisImposto ," + Chr(13)
                SQL = SQL + " CofinsBase ," + Chr(13)
                SQL = SQL + " CofinsImposto ," + Chr(13)
                SQL = SQL + " ValorContabil )" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                'Registro
                SQL = SQL + MSqlStr(TblConsGems("Registro")) + "," + Chr(13)                 'Gems
                SQL = SQL + MSqlNum(BasePis) + "," + Chr(13)                                 'PisBase
                SQL = SQL + MSqlNum(ValorPis) + "," + Chr(13)                                'PisImposto
                SQL = SQL + MSqlNum(BaseCofins) + "," + Chr(13)                              'CofinsBase
                SQL = SQL + MSqlNum(ValorCofins) + "," + Chr(13)                             'CofinsImposto
                SQL = SQL + MSqlNum(ValorContabil) + ")" + Chr(13)                           'ValorContabil
                AbreTabela.SqlSELECT (SQL)
100:
                '****************************************************************************************************************
                TblConsGems.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = False
        '************************************************************************************************************************
End Sub
Private Sub CarregaDevolucoesCliente()
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = True
        Dim ChaveSuperus As Long
        '************************************************************************************************************************
        'D E V O L U Ç Õ E S     D E     C L I E N T E S
        '************************************************************************************************************************
        Me.Caption = MMsn("Excluindo Registros das Pedido de Devoluções de Cliente do Período ...", 2)
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsPedidoDvCli WHERE Registro IN(SELECT Registro FROM LivPisCofins WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND  Data BETWEEN " + DtIniSql + " AND " + DtFinSql + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = MMsn("Selecionando Pedido de Devoluções de Cliente Com Produtos...", 2)
        '************************************************************************************************************************
        
        If IntegracaoTerceiros = True Then
            SQL = " SELECT Registro ," + Chr(13)
            SQL = SQL + " Data AS Data " + Chr(13)
            SQL = SQL + ", Documento AS Nota " + Chr(13)
            SQL = SQL + ", SUBSTR(RegFiscal,3) As ChaveSuperus " + Chr(13)
            SQL = SQL + " FROM EstGems" + Chr(13)
            SQL = SQL + " WHERE Data BETWEEN " + DtIniSql + " AND " + DtFinSql + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
'            SQL = SQL + " AND   CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND   Cfop IN (SELECT Cfop FROM LivPisCofinsCfop)" + Chr(13)
'            SQL = SQL + " AND   EntSai IN (" + MSqlStr("E") + ")" + Chr(13)
            SQL = SQL + " AND   Cfop < " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND   Cfop IN('1202','2203','3202')" + Chr(13)
            SQL = SQL + " AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
            'SQL = SQL + " AND Registro = '01000846'"                                                                                  ' <<<< PARA TESTAR DESMARQUE
            SQL = SQL + " ORDER BY Registro"
        Else
            SQL = " SELECT Registro ," + Chr(13)
            SQL = SQL + " DataPedido AS Data " + Chr(13)
            SQL = SQL + ", Nota " + Chr(13)
            SQL = SQL + ", SUBSTR(RegFiscal,3) As ChaveSuperus " + Chr(13)
            SQL = SQL + " FROM VendaPedido" + Chr(13)
            SQL = SQL + " WHERE DataPedido BETWEEN " + DtIniSql + " AND " + DtFinSql + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   CanceladoOk IS NULL" + Chr(13)
            SQL = SQL + " AND   Cfop IN (SELECT Cfop FROM LivPisCofinsCfop)" + Chr(13)
            SQL = SQL + " AND   EntSai IN (" + MSqlStr("E") + ")" + Chr(13)
            SQL = SQL + " AND   Cfop < " + MSqlStr("5000") + Chr(13)
            SQL = SQL + " AND   Cfop IN('1202','2203','3202')" + Chr(13)
            SQL = SQL + " AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
            'SQL = SQL + " AND Registro = '01000846'"                                                                                  ' <<<< PARA TESTAR DESMARQUE
            SQL = SQL + " ORDER BY Registro"
        End If
        '************************************************************************************************************************
        Xtermometro.Min = 0
        Xtermometro.Value = 0
        Xtermometro.Max = PSqlCount(SQL)
        Xtermometro.Visible = True
        '************************************************************************************************************************
        Set TblConsPedidoDv = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsPedidoDv.EOF) Then
            TblConsPedidoDv.MoveFirst
            While Not (TblConsPedidoDv.EOF)
                ChaveSuperus = IIf(IsNull(TblConsPedidoDv("ChaveSuperus")), 0, TblConsPedidoDv("ChaveSuperus"))
                '****************************************************************************************************************
                SQL = "  SELECT" + Chr(13)
                SQL = SQL + "  V.Data AS Data," + Chr(13)
                SQL = SQL + "  V.BasePis AS BasePis," + Chr(13)
                SQL = SQL + "  SUM(I.Pis) AS ValorPis," + Chr(13)
                SQL = SQL + "  V.BaseCofins AS BaseCofins," + Chr(13)
                SQL = SQL + "  SUM(I.Cofins) AS ValorCofins," + Chr(13)
                SQL = SQL + "  V.ValorContabil AS ValorContabil" + Chr(13)
                SQL = SQL + "  FROM EstGems V, EstGemsItem I" + Chr(13)
                SQL = SQL + "  WHERE V.Registro = " + MSqlStr(TblConsPedidoDv("Registro")) + Chr(13)
                SQL = SQL + "  AND V.Registro = I.Registro" + Chr(13)
                SQL = SQL + "  GROUP BY V.Data, V.BasePis, V.BaseCofins,V.ValorContabil" + Chr(13)
                '*************************************************************************************************************
                Set TblConsBase = AbreTabela.SqlSELECT(SQL)
                
                If TblConsBase.EOF = True Then
                    MsgBox " Nota:" + " " + CStr(TblConsPedidoDv("Nota")) + " " + "Data:" + CStr(TblConsPedidoDv("Data")) + " " + " Chave Registro:" + " " + CStr(ChaveSuperus) + " Sem Itens, Verifique!", vbInformation, "Atenção !!!"
                    GoTo 100
                End If
                '*************************************************************************************************************
                Data = TblConsBase("Data")
                BasePis = MVal(TblConsBase("BasePis"))
                BaseCofins = MVal(TblConsBase("BaseCoFins"))
                ValorPis = MVal(TblConsBase("ValorPis"))
                ValorCofins = MVal(TblConsBase("ValorCofins"))
                ValorContabil = MVal(TblConsBase("ValorContabil"))
                Set TblConsBase = Nothing
                '*************************************************************************************************************
                SQL = " SELECT Registro FROM LivPisCofins" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND   Data = " + MSqlDat(Data)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   Registro = TblCons("Registro")
                Else
                   NovoRegistro
                End If
                '*************************************************************************************************************
                Xtermometro.Value = Xtermometro.Value + 1: DoEvents
                LblMens.Caption = "PedidoDv : " + TblConsPedidoDv("Registro") + "  REGISTRO : " + Registro
                DoEvents
                '*********************************************************************************************************
                SQL = "INSERT INTO LivPisCofinsPedidoDvCli (" + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Pedido ," + Chr(13)
                SQL = SQL + " PisBase ," + Chr(13)
                SQL = SQL + " PisImposto ," + Chr(13)
                SQL = SQL + " CofinsBase ," + Chr(13)
                SQL = SQL + " CofinsImposto ," + Chr(13)
                SQL = SQL + " ValorContabil )" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                'Registro
                SQL = SQL + MSqlStr(TblConsPedidoDv("Registro")) + "," + Chr(13)             'PedidoDv
                SQL = SQL + MSqlNum(BasePis) + "," + Chr(13)                                 'PisBase
                SQL = SQL + MSqlNum(ValorPis) + "," + Chr(13)                                'PisImposto
                SQL = SQL + MSqlNum(BaseCofins) + "," + Chr(13)                              'CofinsBase
                SQL = SQL + MSqlNum(ValorCofins) + "," + Chr(13)                             'CofinsImposto
                SQL = SQL + MSqlNum(ValorContabil) + ")" + Chr(13)                           'ValorContabil
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
100:
                TblConsPedidoDv.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = False
        '************************************************************************************************************************
End Sub
Private Sub CarregaPedidos()
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = True
        Dim ChaveSuperus As Long
        '************************************************************************************************************************
        'P E D I D O S
        '************************************************************************************************************************
        Me.Caption = MMsn("Excluindo Registros das Pedido de Faturamento do Período ...", 2)
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsPedido WHERE Registro IN(SELECT Registro FROM LivPisCofins WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND  Data BETWEEN " + DtIniSql + " AND " + DtFinSql + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = MMsn("Selecionando Pedido de Faturamento Com Produtos...", 2)
        '************************************************************************************************************************
        SQL = " SELECT Registro ," + Chr(13)
        SQL = SQL + " DataPedido AS Data" + Chr(13)
        SQL = SQL + ", Nota " + Chr(13)
        SQL = SQL + ", SUBSTR(RegFiscal,3) As ChaveSuperus " + Chr(13)
        SQL = SQL + " FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE DataPedido BETWEEN " + DtIniSql + " AND " + DtFinSql + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + " AND   Cfop IN (SELECT Cfop FROM LivPisCofinsCfop)" + Chr(13)
        SQL = SQL + " AND   EntSai IN (" + MSqlStr("S") + ")" + Chr(13)
        SQL = SQL + " AND   Cfop >=" + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND   Cfop NOT IN ('5201','6201','7201','5202','5929','6202','7202','5411','6411','6929','7411')" + Chr(13)
        SQL = SQL + " AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
        'SQL = SQL + " AND Registro = '04000544'"                                                                                  ' <<<< PARA TESTAR DESMARQUE
        SQL = SQL + " ORDER BY Registro"
        '************************************************************************************************************************
        Xtermometro.Min = 0
        Xtermometro.Value = 0
        Xtermometro.Max = PSqlCount(SQL)
        Xtermometro.Visible = True
        '************************************************************************************************************************
        Set TblConsPedido = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsPedido.EOF) Then
            TblConsPedido.MoveFirst
            While Not (TblConsPedido.EOF)
                ChaveSuperus = IIf(IsNull(TblConsPedido("ChaveSuperus")), 0, TblConsPedido("ChaveSuperus"))
                '****************************************************************************************************************
               'SQL = " SELECT " + Chr(13)
               'SQL = SQL + " V.DataPedido AS Data," + Chr(13)
               'SQL = SQL + " V.BasePis AS BasePis," + Chr(13)
               'SQL = SQL + " V.ValorPis AS ValorPis," + Chr(13)
               'SQL = SQL + " V.BaseCofins AS BaseCofins," + Chr(13)
               'SQL = SQL + " V.ValorCofins AS ValorCofins," + Chr(13)
               'SQL = SQL + " V.ValorContabil AS ValorContabil" + Chr(13)
               'SQL = SQL + " FROM  VendaPedido V" + Chr(13)
               'SQL = SQL + " WHERE V.Registro = " + MSqlStr(TblConsPedido("Registro"))
                '****************************************************************************************************************
                SQL = "  SELECT" + Chr(13)
                SQL = SQL + "  V.DataPedido AS Data," + Chr(13)
                SQL = SQL + "  V.BasePis AS BasePis," + Chr(13)
'Alterado em : 27/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.PisBase * I.AliquotaPis/100) AS ValorPis," + Chr(13)
                SQL = SQL + "  SUM(I.Pis) AS ValorPis," + Chr(13)
                SQL = SQL + "  V.BaseCofins AS BaseCofins," + Chr(13)
'Alterado em : 27/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.CofinsBase * I.AliquotaCofins/100) AS ValorCofins," + Chr(13)
                SQL = SQL + "  SUM(I.Cofins) AS ValorCofins," + Chr(13)
                SQL = SQL + "  V.ValorContabil AS ValorContabil" + Chr(13)
                SQL = SQL + "  FROM VendaPedido V,VendaPedidoItem I" + Chr(13)
                SQL = SQL + "  WHERE V.Registro = " + MSqlStr(TblConsPedido("Registro")) + Chr(13)
                SQL = SQL + "  AND V.Registro = I.Registro" + Chr(13)
                SQL = SQL + "  GROUP BY V.DataPedido, V.BasePis, V.BaseCofins,V.ValorContabil" + Chr(13)
                '*************************************************************************************************************
                Set TblConsBase = AbreTabela.SqlSELECT(SQL)
                '*************************************************************************************************************
                
                If TblConsBase.EOF = True Then
                    MsgBox " Nota:" + " " + CStr(TblConsPedido("Nota")) + " " + "Data:" + CStr(TblConsPedido("Data")) + " " + " Chave Registro:" + " " + CStr(ChaveSuperus) + " Sem Itens, Verifique!", vbInformation, "Atenção !!!"
                    GoTo 100
                End If
'Alterado em : 28/03/2012 por Junior e Evandro
                'SQL = " SELECT SUM(PisBase) AS PisBase,SUM(Pis) AS Pis,SUM(CofinsBase) AS CofinsBase,SUM(Cofins) AS Cofins" + Chr(13)
                'SQL = SQL + " FROM VendaPedidoItem" + Chr(13)
                'SQL = SQL + " WHERE CstPis >'03'" + Chr(13)
                'SQL = SQL + " WHERE CstPis >='01'" + Chr(13)
                'SQL = SQL + " AND   Registro = " + MSqlStr(TblConsPedido("Registro"))
                'Set TblConsBaseEstorno = AbreTabela.SqlSELECT(SQL)
                '*************************************************************************************************************
                Data = TblConsBase("Data")
                BasePis = MVal(TblConsBase("BasePis")) ' - MVal(TblConsBaseEstorno("PisBase"))
                BaseCofins = MVal(TblConsBase("BaseCoFins")) ' - MVal(TblConsBaseEstorno("CofinsBase"))
                ValorPis = MVal(TblConsBase("ValorPis")) ' - MVal(TblConsBaseEstorno("Pis"))
                ValorCofins = MVal(TblConsBase("ValorCofins")) ' - MVal(TblConsBaseEstorno("Cofins"))
                ValorContabil = MVal(TblConsBase("ValorContabil"))
                Set TblConsBase = Nothing
                'Set TblConsBaseEstorno = Nothing
                '*************************************************************************************************************
                SQL = " SELECT Registro FROM LivPisCofins" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND   Data = " + MSqlDat(Data)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   Registro = TblCons("Registro")
                Else
                   NovoRegistro
                End If
                '****************************************************************************************************************
                Xtermometro.Value = Xtermometro.Value + 1: DoEvents
                LblMens.Caption = "Pedido : " + TblConsPedido("Registro") + "  REGISTRO : " + Registro
                DoEvents
                '*********************************************************************************************************
                SQL = "INSERT INTO LivPisCofinsPedido (" + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Pedido ," + Chr(13)
                SQL = SQL + " PisBase ," + Chr(13)
                SQL = SQL + " PisImposto ," + Chr(13)
                SQL = SQL + " CofinsBase ," + Chr(13)
                SQL = SQL + " CofinsImposto ," + Chr(13)
                SQL = SQL + " ValorContabil )" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                'Registro
                SQL = SQL + MSqlStr(TblConsPedido("Registro")) + "," + Chr(13)             'PedidoDv
                SQL = SQL + MSqlNum(BasePis) + "," + Chr(13)                                 'PisBase
                SQL = SQL + MSqlNum(ValorPis) + "," + Chr(13)                                'PisImposto
                SQL = SQL + MSqlNum(BaseCofins) + "," + Chr(13)                              'CofinsBase
                SQL = SQL + MSqlNum(ValorCofins) + "," + Chr(13)                             'CofinsImposto
                SQL = SQL + MSqlNum(ValorContabil) + ")" + Chr(13)                           'ValorContabil
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
100:
                TblConsPedido.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = False
        '************************************************************************************************************************
End Sub
Private Sub CarregaDevolucoesFornecedores()
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = True
        Dim ChaveSuperus As Long
        '************************************************************************************************************************
        'P E D I D O S  D E V O L U C O E S
        '************************************************************************************************************************
        Me.Caption = MMsn("Excluindo Registros das Pedido de Devoluções de Faturamento do Período ...", 2)
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsPedidoDv WHERE Registro IN(SELECT Registro FROM LivPisCofins WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND Data BETWEEN " + DtIniSql + " AND " + DtFinSql + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = MMsn("Selecionando Pedido de Devoluções de Faturamento Com Produtos...", 2)
        '************************************************************************************************************************
        SQL = " SELECT Registro ," + Chr(13)
        SQL = SQL + " DataPedido AS Data" + Chr(13)
        SQL = SQL + ", Nota " + Chr(13)
        SQL = SQL + ", SUBSTR(RegFiscal,3) As ChaveSuperus " + Chr(13)
        SQL = SQL + " FROM VendaPedido" + Chr(13)
        SQL = SQL + " WHERE DataPedido BETWEEN " + DtIniSql + " AND " + DtFinSql + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + " AND   Cfop IN (SELECT Cfop FROM LivPisCofinsCfop)" + Chr(13)
        SQL = SQL + " AND   EntSai IN (" + MSqlStr("S") + ")" + Chr(13)
        SQL = SQL + " AND   Cfop >=" + MSqlStr("5000") + Chr(13)
        SQL = SQL + " AND   Cfop IN ('5201','6201','7201','5202','6202','7202','5411','6411','7411')" + Chr(13)
        SQL = SQL + " AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
       'SQL = SQL + " AND Registro = '01010893'"                                                                                  ' <<<< PARA TESTAR DESMARQUE
        SQL = SQL + " ORDER BY Registro"
        '************************************************************************************************************************
        Xtermometro.Min = 0
        Xtermometro.Value = 0
        Xtermometro.Max = PSqlCount(SQL)
        Xtermometro.Visible = True
        '************************************************************************************************************************
        Set TblConsPedidoDv = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsPedidoDv.EOF) Then
            TblConsPedidoDv.MoveFirst
            While Not (TblConsPedidoDv.EOF)
                ChaveSuperus = IIf(IsNull(TblConsPedidoDv("ChaveSuperus")), 0, TblConsPedidoDv("ChaveSuperus"))
               '****************************************************************************************************************
               'SQL = " SELECT " + Chr(13)
               'SQL = SQL + " V.DataPedido AS Data," + Chr(13)
               'SQL = SQL + " V.BasePis AS BasePis," + Chr(13)
               'SQL = SQL + " V.ValorPis AS ValorPis," + Chr(13)
               'SQL = SQL + " V.BaseCofins AS BaseCofins," + Chr(13)
               'SQL = SQL + " V.ValorCofins AS ValorCofins," + Chr(13)
               'SQL = SQL + " V.ValorContabil AS ValorContabil" + Chr(13)
               'SQL = SQL + " FROM  VendaPedido V" + Chr(13)
               'SQL = SQL + " WHERE V.Registro = " + MSqlStr(TblConsPedidoDv("Registro"))
                '****************************************************************************************************************
                SQL = "  SELECT" + Chr(13)
                SQL = SQL + "  V.DataPedido AS Data," + Chr(13)
                SQL = SQL + "  V.BasePis AS BasePis," + Chr(13)
'Alterado em : 27/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.PisBase * I.AliquotaPis/100) AS ValorPis," + Chr(13)
                SQL = SQL + "  SUM(I.Pis) AS ValorPis," + Chr(13)
                SQL = SQL + "  V.BaseCofins AS BaseCofins," + Chr(13)
'Alterado em : 27/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.CofinsBase * I.AliquotaCofins/100) AS ValorCofins," + Chr(13)
                SQL = SQL + "  SUM(I.Cofins) AS ValorCofins," + Chr(13)
                SQL = SQL + "  V.ValorContabil AS ValorContabil" + Chr(13)
                SQL = SQL + "  FROM VendaPedido V,VendaPedidoItem I" + Chr(13)
                SQL = SQL + "  WHERE V.Registro = " + MSqlStr(TblConsPedidoDv("Registro")) + Chr(13)
                SQL = SQL + "  AND V.Registro = I.Registro" + Chr(13)
                SQL = SQL + "  GROUP BY V.DataPedido, V.BasePis, V.BaseCofins,V.ValorContabil" + Chr(13)
                '****************************************************************************************************************
                Set TblConsBase = AbreTabela.SqlSELECT(SQL)
                
                If TblConsBase.EOF = True Then
                    MsgBox " Nota:" + " " + CStr(TblConsPedidoDv("Nota")) + " " + "Data:" + CStr(TblConsPedidoDv("Data")) + " " + " Chave Registro:" + " " + CStr(ChaveSuperus) + " Sem Itens, Verifique!", vbInformation, "Atenção !!!"
                    GoTo 100
                End If
'Alterado em : 28/03/2012 por Junior e Evandro
                '*************************************************************************************************************
                'SQL = " SELECT SUM(PisBase) AS PisBase,SUM(Pis) AS Pis,SUM(CofinsBase) AS CofinsBase,SUM(Cofins) AS Cofins" + Chr(13)
                'SQL = SQL + " FROM VendaPedidoItem" + Chr(13)
                'SQL = SQL + " WHERE CstPis >'03'" + Chr(13)
                'SQL = SQL + " AND   Registro = " + MSqlStr(TblConsPedidoDv("Registro"))
                'Set TblConsBaseEstorno = AbreTabela.SqlSELECT(SQL)
                '*************************************************************************************************************
                Data = TblConsBase("Data")
                BasePis = MVal(TblConsBase("BasePis")) ' - MVal(TblConsBaseEstorno("PisBase"))
                BaseCofins = MVal(TblConsBase("BaseCoFins")) ' - MVal(TblConsBaseEstorno("CofinsBase"))
                ValorPis = MVal(TblConsBase("ValorPis")) ' - MVal(TblConsBaseEstorno("Pis"))
                ValorCofins = MVal(TblConsBase("ValorCofins")) ' - MVal(TblConsBaseEstorno("Cofins"))
                ValorContabil = MVal(TblConsBase("ValorContabil"))
                Set TblConsBase = Nothing
               ' Set TblConsBaseEstorno = Nothing
                '*************************************************************************************************************
                SQL = " SELECT Registro FROM LivPisCofins" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND   Data = " + MSqlDat(Data)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   Registro = TblCons("Registro")
                Else
                   NovoRegistro
                End If
                '****************************************************************************************************************
                Xtermometro.Value = Xtermometro.Value + 1: DoEvents
                LblMens.Caption = "Pedido : " + TblConsPedidoDv("Registro") + "  REGISTRO : " + Registro
                DoEvents
                '*************************************************************************************************************
                SQL = "INSERT INTO LivPisCofinsPedidoDv (" + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Pedido ," + Chr(13)
                SQL = SQL + " PisBase ," + Chr(13)
                SQL = SQL + " PisImposto ," + Chr(13)
                SQL = SQL + " CofinsBase ," + Chr(13)
                SQL = SQL + " CofinsImposto ," + Chr(13)
                SQL = SQL + " ValorContabil )" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                'Registro
                SQL = SQL + MSqlStr(TblConsPedidoDv("Registro")) + "," + Chr(13)             'PedidoDv
                SQL = SQL + MSqlNum(BasePis) + "," + Chr(13)                                 'PisBase
                SQL = SQL + MSqlNum(ValorPis) + "," + Chr(13)                                'PisImposto
                SQL = SQL + MSqlNum(BaseCofins) + "," + Chr(13)                              'CofinsBase
                SQL = SQL + MSqlNum(ValorCofins) + "," + Chr(13)                             'CofinsImposto
                SQL = SQL + MSqlNum(ValorContabil) + ")" + Chr(13)                           'ValorContabil
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
100:
                TblConsPedidoDv.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = False
        '************************************************************************************************************************
End Sub
Private Sub CarregaEcf()
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = True
        Dim ChaveSuperus As Long
        '************************************************************************************************************************
        'E C F S
        '************************************************************************************************************************
        Me.Caption = MMsn("Excluindo Registros das Ecf de Faturamento do Período ...", 2)
        '************************************************************************************************************************
        SQL = " DELETE LivPisCofinsEcf WHERE Registro IN(SELECT Registro FROM LivPisCofins WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND  Data BETWEEN " + DtIniSql + " AND " + DtFinSql + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Caption = MMsn("Selecionando Ecf de Faturamento Com Produtos...", 2)
        '************************************************************************************************************************
        SQL = " SELECT Registro ," + Chr(13)
        SQL = SQL + " Data AS Data " + Chr(13)
        SQL = SQL + ", Ecf " + Chr(13)
        SQL = SQL + ", RegFiscal As ChaveSuperus "
        SQL = SQL + " FROM VendaEcf" + Chr(13)
        SQL = SQL + " WHERE Data BETWEEN " + DtIniSql + " AND " + DtFinSql + Chr(13)
        SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE IncidentePisCofins IS NOT NULL)" + Chr(13)
        SQL = SQL + " AND   Registro IN (SELECT DISTINCT Registro FROM VendaEcfItem)" + Chr(13)
    '   SQL = SQL + " AND   Registro = '01000846'" + Chr(13)                                                                            ' <<<< PARA TESTAR DESMARQUE
        SQL = SQL + " ORDER BY Registro"
        '************************************************************************************************************************
        Xtermometro.Min = 0
        Xtermometro.Value = 0
        Xtermometro.Max = PSqlCount(SQL)
        Xtermometro.Visible = True
        '************************************************************************************************************************
        Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsEcf.EOF) Then
            TblConsEcf.MoveFirst
            While Not (TblConsEcf.EOF)
                ChaveSuperus = IIf(IsNull(TblConsEcf("ChaveSuperus")), 0, TblConsEcf("ChaveSuperus"))
                '****************************************************************************************************************
               'SQL = " SELECT " + Chr(13)
               'SQL = SQL + " V.Data AS Data," + Chr(13)
               'SQL = SQL + " V.BasePis AS BasePis," + Chr(13)
               'SQL = SQL + " V.ValorPis AS ValorPis," + Chr(13)
               'SQL = SQL + " V.BaseCofins AS BaseCofins," + Chr(13)
               'SQL = SQL + " V.ValorCofins AS ValorCofins," + Chr(13)
               'SQL = SQL + " V.ValorContabil AS ValorContabil" + Chr(13)
               'SQL = SQL + " FROM  VendaEcf V" + Chr(13)
               'SQL = SQL + " WHERE V.Registro = " + MSqlStr(TblConsEcf("Registro"))
                '*************************************************************************************************************
                SQL = "  SELECT" + Chr(13)
                SQL = SQL + "  V.Data AS Data," + Chr(13)
                SQL = SQL + "  V.BasePis AS BasePis," + Chr(13)
'Alterado em : 23/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.PisBase * I.AliquotaPis/100) AS ValorPis," + Chr(13)
                SQL = SQL + "  SUM(I.Pis) AS ValorPis," + Chr(13)
                SQL = SQL + "  V.BaseCofins AS BaseCofins," + Chr(13)
'Alterado em : 23/03/2012 por Junior e Evandro
                'SQL = SQL + "  SUM(I.CofinsBase * I.AliquotaCofins/100) AS ValorCofins," + Chr(13)
                SQL = SQL + "  SUM(I.Cofins) AS ValorCofins," + Chr(13)
                SQL = SQL + "  V.ValorContabil AS ValorContabil" + Chr(13)
                SQL = SQL + "  FROM VendaEcf V,VendaEcfCupomItem I" + Chr(13)
                SQL = SQL + "  WHERE V.Registro = " + MSqlStr(TblConsEcf("Registro")) + Chr(13)
                SQL = SQL + "  AND V.Registro = I.Registro" + Chr(13)
                SQL = SQL + "  GROUP BY V.Data, V.BasePis, V.BaseCofins,V.ValorContabil" + Chr(13)
               '*************************************************************************************************************
                Set TblConsBase = AbreTabela.SqlSELECT(SQL)
                
                If TblConsBase.EOF = True Then
                    MsgBox " ECF:" + " " + CStr(TblConsEcf("Ecf")) + " " + "Data:" + CStr(TblConsEcf("Data")) + " " + " Chave Registro:" + " " + CStr(ChaveSuperus) + " Sem Itens, Verifique!", vbInformation, "Atenção !!!"
                    GoTo 100
                End If
                
                '*************************************************************************************************************
                Data = TblConsBase("Data")
                BasePis = TblConsBase("BasePis")
                BaseCofins = TblConsBase("BaseCoFins")
                ValorPis = TblConsBase("ValorPis")
                ValorCofins = TblConsBase("ValorCofins")
                ValorContabil = MVal(TblConsBase("ValorContabil"))
                Set TblConsBase = Nothing
                '*************************************************************************************************************
                SQL = " SELECT Registro FROM LivPisCofins" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
                SQL = SQL + " AND   Data = " + MSqlDat(Data)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   Registro = TblCons("Registro")
                Else
                   NovoRegistro
                End If
                '****************************************************************************************************************
                Xtermometro.Value = Xtermometro.Value + 1: DoEvents
                LblMens.Caption = "ECF : " + TblConsEcf("Registro") + "  REGISTRO : " + Registro
                DoEvents
                '****************************************************************************************************************
                SQL = "INSERT INTO LivPisCofinsEcf (" + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Ecf ," + Chr(13)
                SQL = SQL + " PisBase ," + Chr(13)
                SQL = SQL + " PisImposto ," + Chr(13)
                SQL = SQL + " CofinsBase ," + Chr(13)
                SQL = SQL + " CofinsImposto ," + Chr(13)
                SQL = SQL + " ValorContabil )" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                'Registro
                SQL = SQL + MSqlStr(TblConsEcf("Registro")) + "," + Chr(13)                  'Ecf
                SQL = SQL + MSqlNum(BasePis) + "," + Chr(13)                                 'PisBase
                SQL = SQL + MSqlNum(ValorPis) + "," + Chr(13)                                'PisImposto
                SQL = SQL + MSqlNum(BaseCofins) + "," + Chr(13)                              'CofinsBase
                SQL = SQL + MSqlNum(ValorCofins) + "," + Chr(13)                             'CofinsImposto
                SQL = SQL + MSqlNum(ValorContabil) + ")" + Chr(13)                           'ValorContabil
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
100:
                TblConsEcf.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        LblMens.Caption = ""
        LblMens.Visible = False
        '************************************************************************************************************************

End Sub
Private Sub CfopFiltro()
    FraVincCfop.Visible = True
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaCfop.Clear
    ListaCfopSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCfop"
    SQL = SQL + " WHERE Codigo NOT IN (SELECT Cfop FROM LivPisCofinsCfop) ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaCfop.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCfop"
    SQL = SQL + " WHERE Codigo IN (SELECT Cfop FROM LivPisCofinsCfop) ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaCfopSelecionado.AddItem (TblCons("Codigo") + "-" + TblCons("Nome"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    CmdCfopOk.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ListaCfop_DblClick()
    Lista = ListaCfop
    If Lista = "" Then Exit Sub
    ListaCfopSelecionado.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCfop.ListCount - 1
        If ListaCfop.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCfop.List(A)
        End If
    Next A
    ListaCfop.Clear
    For A = 1 To AA
        ListaCfop.AddItem (Cpo(A))
    Next A
    ListaCfop.SetFocus
End Sub
Private Sub ListaCfopSelecionado_DblClick()
    Lista = ListaCfopSelecionado
    If Lista = "" Then Exit Sub
    ListaCfop.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        If ListaCfopSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaCfopSelecionado.List(A)
        End If
    Next A
    ListaCfopSelecionado.Clear
    For A = 1 To AA
        ListaCfopSelecionado.AddItem (Cpo(A))
    Next A
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub CmdTodosCfop_Click()
    For A = 0 To ListaCfop.ListCount - 1
        ListaCfopSelecionado.AddItem (ListaCfop.List(A))
    Next A
    ListaCfop.Clear
    ListaCfopSelecionado.SetFocus
End Sub
Private Sub CmdNenhumCfop_Click()
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        ListaCfop.AddItem (ListaCfopSelecionado.List(A))
    Next A
    ListaCfopSelecionado.Clear
    ListaCfop.SetFocus
End Sub
Private Sub CmdCfopOk_Click()
    SQL = "DELETE LivPisCofinsCfop"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 0 To ListaCfopSelecionado.ListCount - 1
        SQL = "INSERT INTO LivPisCofinsCfop (CFOP) VALUES (" + MSqlStr(Left(ListaCfopSelecionado.List(A), 4)) + ")"
        AbreTabela.SqlSELECT (SQL)
    Next A
    '****************************************************************************************************************************
    FraVincCfop.Visible = False
    Limpa_Campos
    Ativa_Botao
    Exit Sub
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    ListaEmpresa.RemoveItem (ListaEmpresa.ListIndex)
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    ListaEmpresaSelecionado.RemoveItem (ListaEmpresaSelecionado.ListIndex)
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub AjustarDifEcf()
    Me.Show
    DoEvents
    MesBase = "01/07/2005"
100
    UltDia = MDataUlt(Format(MesBase, "MMYY"))
    For Lj = 1 To 20
        Emp = MFormat(Lj, "##")
        SQL = "SELECT  Registro,Ecf,Data,Sum(ValorContabil) AS  ValorContabil,Sum(ValorProduto) AS  ValorProduto,Sum(ValorContabil)-Sum(ValorProduto) AS  DIFERENCA" + Chr(13)
        SQL = SQL + " FROM" + Chr(13)
        SQL = SQL + " (" + Chr(13)
        SQL = SQL + "    SELECT  Registro,Ecf,Data,ValorContabil,0 AS ValorProduto" + Chr(13)
        SQL = SQL + "    FROM VendaEcf" + Chr(13)
        SQL = SQL + "    WHERE Registro IN" + Chr(13)
        SQL = SQL + "    (" + Chr(13)
        SQL = SQL + "        SELECT Registro FROM" + Chr(13)
        SQL = SQL + "        (" + Chr(13)
        SQL = SQL + "          SELECT  Registro,Sum(Total) FROM  VendaEcfProd" + Chr(13)
        SQL = SQL + "          WHERE" + Chr(13)
        SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")   GROUP BY Registro" + Chr(13)
        SQL = SQL + "              MINUS" + Chr(13)
        SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
        SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + "  GROUP BY Registro" + Chr(13)
        SQL = SQL + "          UNION " + Chr(13)
        SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
        SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + "  GROUP BY Registro" + Chr(13)
        SQL = SQL + "              MINUS" + Chr(13)
        SQL = SQL + "          SELECT  Registro,Sum(Total) FROM  VendaEcfProd" + Chr(13)
        SQL = SQL + "          WHERE" + Chr(13)
        SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")   GROUP BY Registro" + Chr(13)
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
        SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")   GROUP BY Registro" + Chr(13)
        SQL = SQL + "              MINUS" + Chr(13)
        SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
        SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + "  GROUP BY Registro" + Chr(13)
        SQL = SQL + "          UNION " + Chr(13)
        SQL = SQL + "          SELECT  Registro,Sum(ValorContabil) FROM VendaEcf" + Chr(13)
        SQL = SQL + "          WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + "  GROUP BY Registro" + Chr(13)
        SQL = SQL + "              MINUS" + Chr(13)
        SQL = SQL + "          SELECT  Registro,Sum(Total) FROM  VendaEcfProd" + Chr(13)
        SQL = SQL + "          WHERE" + Chr(13)
        SQL = SQL + "          Registro IN (SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Emp) + " AND Data BETWEEN " + MSqlDat(MesBase) + " AND " + MSqlDat(UltDia) + ")   GROUP BY Registro" + Chr(13)
        SQL = SQL + "         )" + Chr(13)
        SQL = SQL + "     )" + Chr(13)
        SQL = SQL + "    GROUP BY" + Chr(13)
        SQL = SQL + "    VendaEcf.Registro,VendaEcf.Ecf,VendaEcf.Data" + Chr(13)
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " Registro,Ecf,Data" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Me.Caption = " AJUSTANDO : " + Format(TblCons("Data"), "DD/MM/YYYY") + "  Ecf : " + TblCons("Ecf") + "  Registro : " + TblCons("Registro")
                SQL = "SELECT Total FROM VendaEcfProd WHERE Registro = " + MSqlStr(TblCons("Registro")) + " AND Produto = " + MSqlStr("02951-3")
                Set TblConsProd = AbreTabela.SqlSELECT(SQL)
                VrAntes = 0
                If Not (TblConsProd.EOF) Then VrAntes = TblConsProd("Total")
                Set TblConsProd = Nothing
                SQL = "INSERT INTO VendaEcfProd (Registro,Produto,Quantidade,Unitario,Total) VALUES ("
                SQL = SQL + MSqlStr(TblCons("Registro")) + ","
                SQL = SQL + MSqlStr("02951-3") + ","
                SQL = SQL + MSqlNum(1) + ","
                SQL = SQL + MSqlNum(VrAntes + TblCons("DIFERENCA")) + ","
                SQL = SQL + MSqlNum(VrAntes + TblCons("DIFERENCA")) + ")"
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    Next Lj
    '****************************************************************************************************************************
    DoEvents
    ProxMes = MDataPrx(Format(MesBase, "MMYY"))
    MesBase = "01/" + Left(ProxMes, 2) + "/20" + Right(ProxMes, 2)
    If MesBase = "01/07/2006" Then End
    GoTo 100
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
