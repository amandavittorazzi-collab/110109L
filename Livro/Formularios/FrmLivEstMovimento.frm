VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivEstMovimento 
   Caption         =   "Manutenção de Movimentações de Estoques Fiscais"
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
   Icon            =   "FrmLivEstMovimento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrameGeral 
      Height          =   5895
      Left            =   50
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.Frame FraMovimentoPrincipal 
         Caption         =   "FraMovimentoPrincipal"
         Height          =   3105
         Left            =   330
         TabIndex        =   4
         Top             =   1020
         Width           =   10500
         Begin VB.Frame FraMovimento 
            Caption         =   "FraMovimento"
            Height          =   2800
            Left            =   100
            TabIndex        =   5
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollMovimento 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               SmallChange     =   600
               TabIndex        =   10
               Top             =   2340
               Width           =   7400
            End
            Begin VB.Frame FraMovimentoBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   6
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdMovimento 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   7
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivEstMovimento.frx":08CA
               End
               Begin Threed.SSCommand CmdMovimento 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   8
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivEstMovimento.frx":0BE4
               End
               Begin Threed.SSCommand CmdMovimento 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   9
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivEstMovimento.frx":0D3E
               End
            End
            Begin VB.Frame FraMovimentoBase 
               Caption         =   "FraMovimentoBase"
               Height          =   2100
               Left            =   680
               TabIndex        =   11
               Top             =   120
               Width           =   9500
               Begin VB.Frame FraMovimentoNavega 
                  Caption         =   "FraMovimentoNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   12
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridMovimento 
                     Bindings        =   "FrmLivEstMovimento.frx":12D8
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   13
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
                     ColumnCount     =   18
                     BeginProperty Column00 
                        DataField       =   "Registro"
                        Caption         =   "Registro"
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
                     BeginProperty Column02 
                        DataField       =   "Inicial"
                        Caption         =   "Inicial"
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
                        DataField       =   "Inicialcm"
                        Caption         =   "Inicial CM"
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
                     BeginProperty Column04 
                        DataField       =   "Inicialtotal"
                        Caption         =   "Inicial Total"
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
                     BeginProperty Column05 
                        DataField       =   "Tipo"
                        Caption         =   "Tipo"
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
                     BeginProperty Column07 
                        DataField       =   "Unitario"
                        Caption         =   "Unitario"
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
                     BeginProperty Column08 
                        DataField       =   "Ipi"
                        Caption         =   "Ipi"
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
                     BeginProperty Column09 
                        DataField       =   "Icms"
                        Caption         =   "Icms"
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
                        DataField       =   "Piscofins"
                        Caption         =   "Pis Cofins"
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
                     BeginProperty Column11 
                        DataField       =   "Segfrete"
                        Caption         =   "Seg.Frete"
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
                     BeginProperty Column12 
                        DataField       =   "Custo"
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
                     BeginProperty Column13 
                        DataField       =   "Custototal"
                        Caption         =   "Custo Total"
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
                     BeginProperty Column14 
                        DataField       =   "Final"
                        Caption         =   "Final"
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
                     BeginProperty Column15 
                        DataField       =   "Finalcm"
                        Caption         =   "Final CM"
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
                     BeginProperty Column16 
                        DataField       =   "Finaltotal"
                        Caption         =   "Final Total"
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
                     BeginProperty Column17 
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
                     SplitCount      =   1
                     BeginProperty Split0 
                        ScrollBars      =   0
                        BeginProperty Column00 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1604,976
                        EndProperty
                        BeginProperty Column01 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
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
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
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
                        BeginProperty Column14 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column15 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column16 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column17 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraMovimentoDados 
                  Caption         =   "                                                                                           FraMovimentoDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   14
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   17
                     Left            =   5190
                     TabIndex        =   32
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   16
                     Left            =   4920
                     TabIndex        =   31
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   15
                     Left            =   4635
                     TabIndex        =   30
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   14
                     Left            =   4350
                     TabIndex        =   29
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   13
                     Left            =   4065
                     TabIndex        =   28
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   12
                     Left            =   3780
                     TabIndex        =   27
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   11
                     Left            =   3495
                     TabIndex        =   26
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   10
                     Left            =   3210
                     TabIndex        =   25
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   9
                     Left            =   2925
                     TabIndex        =   24
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   8
                     Left            =   2640
                     TabIndex        =   23
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   7
                     Left            =   2355
                     TabIndex        =   22
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   6
                     Left            =   2070
                     TabIndex        =   21
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   5
                     Left            =   1785
                     TabIndex        =   20
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   4
                     Left            =   1500
                     TabIndex        =   19
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   3
                     Left            =   1215
                     TabIndex        =   18
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     TabIndex        =   17
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     TabIndex        =   16
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridMovimento 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   15
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdMovimentoFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstMovimento.frx":12F0
               Style           =   1  'Graphical
               TabIndex        =   33
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdMovimentoPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstMovimento.frx":1BBA
               Style           =   1  'Graphical
               TabIndex        =   34
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdMovimentoNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstMovimento.frx":2484
               Style           =   1  'Graphical
               TabIndex        =   35
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdMovimentoLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmLivEstMovimento.frx":2D4E
               Style           =   1  'Graphical
               TabIndex        =   36
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdMovimentoScroll 
               Height          =   1335
               Left            =   450
               TabIndex        =   37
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
      Begin VB.TextBox TxtProduto 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1230
         MaxLength       =   8
         TabIndex        =   2
         Top             =   300
         Width           =   1080
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   39
         Top             =   5130
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10920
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
         Left            =   0
         Top             =   5400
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
               Picture         =   "FrmLivEstMovimento.frx":3618
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":3934
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":3C50
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":3F6C
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":4848
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":4B64
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":4FB8
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":540C
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivEstMovimento.frx":5728
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10530
         TabIndex        =   38
         ToolTipText     =   "EFETIVAR"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   952
         _StockProps     =   78
         Picture         =   "FrmLivEstMovimento.frx":5A42
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   495
         TabIndex        =   1
         Top             =   300
         Width           =   585
      End
      Begin VB.Label LblProdutoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2340
         TabIndex        =   3
         Top             =   300
         Width           =   7995
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   40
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
         NumButtons      =   7
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importar"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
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
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivEstMovimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCadProduto As Recordset
Dim TblCadProdutoAux As Recordset
Dim Produto As String
Dim DataBaseInicial As String
Dim DataBaseFinal As String
'*********************************************************************************************************************************
'************************************************** MOVIMENTO ********************************************************************
'*********************************************************************************************************************************
Dim TabelaCriada  As String
Dim ColunaMovimentoSel As String
Dim WithEvents TblGridLivEstMovimento As Recordset
Attribute TblGridLivEstMovimento.VB_VarHelpID = -1
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    On Error Resume Next
    '****************************************************************************************************************************
    '********************************************* MOVIMENTO ********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivEstMovimentoTmp"
    IndiceTmp = "Produto,Sequencia"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* MOVIMENTO ********************************************************************
    '****************************************************************************************************************************
    Set TblGridLivEstMovimento = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
    '****************************************************************************************************************************
    DataBaseInicial = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
    DataBaseFinal = MDataUlt(Format(TblWorkEmp("Data"), "MMYY"))
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    FrameGeral.Visible = True
    Opcao = ""
    MensStatusBar ""
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtProduto.Enabled = True
    FraMovimentoPrincipal.Enabled = True
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Desativa_Campos()
    TxtProduto.Enabled = False
    FraMovimentoPrincipal.Enabled = False
    CmdOkEfetivar.Visible = False
End Sub
Private Sub Ler_Tabela()
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayMovimento
    '****************************************************************************************************************************
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtProduto Then Exit Sub
    TabelaCriada = TxtProduto
    '****************************************************************************************************************************
    '********************************************* MOVIMENTO ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivEstMovimentoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivEstMovimentoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  LivEstMovimento " + Chr(13)
    SQL = SQL + " WHERE Produto = " + MSqlStr(TxtProduto) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataBaseInicial) + " AND " + MsqlDat(DataBaseFinal) + Chr(13)
    SQL = SQL + " ORDER BY Empresa,Data,Tipo,Registro,Gems"
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* MOVIMENTO ********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE LivEstMovimento WHERE Produto = " + MSqlStr(TxtProduto) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataBaseInicial) + " AND " + MsqlDat(DataBaseFinal)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO LivEstMovimento SELECT * FROM  LivEstMovimentoTmp" + Chr(13)
    SQL = SQL + " WHERE Produto = " + MSqlStr(TxtProduto) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MsqlDat(DataBaseInicial) + " AND " + MsqlDat(DataBaseFinal)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT Data FROM LivEstMovimentoFlag" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Produto = " + MSqlStr(TxtProduto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = " INSERT INTO LivEstMovimentoFlag (Empresa,Data,Produto)" + " VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MsqlDat(DataBaseInicial) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtProduto) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Else
        If CDate(TblCons("Data") > CDate(DataBaseInicial)) Then
            SQL = " UPDATE LivEstMovimentoFlag SET" + Chr(13)
            SQL = SQL + " Data = " + MsqlDat(DataBaseInicial) + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Produto = " + MSqlStr(TxtProduto)
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
    TxtProduto = ""
    LblProdutoDescricao.Caption = ""
    FocoPoint = False
    TxtProduto.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* MOVIMENTO ********************************************************************
    '****************************************************************************************************************************
    ScrollMovimento = 0
    For A = 0 To 17
        TxtGridMovimento(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivEstMovimentoTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivEstMovimento.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivEstMovimento.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMovimento.DataSource = TblGridLivEstMovimento
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* MOVIMENTO ********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollMovimento.Min = 0
    ScrollMovimento.Value = 0
    ScrollMovimento.Max = 0
    For A = 0 To 17
        TxtGridMovimento(A).Alignment = DBGridMovimento.Columns(A).Alignment
        TxtGridMovimento(A).Top = 0
        TxtGridMovimento(A).Left = PosL
        TxtGridMovimento(A).Width = DBGridMovimento.Columns(A).Width
        ScrollMovimento.Max = ScrollMovimento.Max + DBGridMovimento.Columns(A).Width
        PosL = PosL + DBGridMovimento.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraMovimentoPrincipal.Caption = ""
    FraMovimento.Caption = ""
    FraMovimentoBase.Caption = ""
    FraMovimentoNavega.Caption = ""
    FraMovimentoDados.Caption = ""
    FraMovimentoBase.BorderStyle = 0
    FraMovimentoNavega.BorderStyle = 0
    FraMovimentoDados.BorderStyle = 0
    FraMovimentoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridMovimento.Left = 100
    DBGridMovimento.Top = 50
    DBGridMovimento.Height = 1420
    DBGridMovimento.Width = PosL
    '****************************************************************************************************************************
    FraMovimento.Left = 100
    FraMovimento.Top = 150
    FraMovimento.Height = 2800
    FraMovimento.Width = 10300
    '****************************************************************************************************************************
    FraMovimentoBase.Left = 700
    FraMovimentoBase.Top = 120
    FraMovimentoBase.Height = 2100
    FraMovimentoBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraMovimentoNavega.Left = 0
    FraMovimentoNavega.Top = 0
    FraMovimentoNavega.Height = 1500
    FraMovimentoNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraMovimentoDados.Left = 0
    FraMovimentoDados.Top = 1500
    FraMovimentoDados.Height = 500
    FraMovimentoDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraMovimentoBotao.Left = 1000
    FraMovimentoBotao.Top = 2300
    FraMovimentoBotao.Height = 400
    FraMovimentoBotao.Width = 1300
    '****************************************************************************************************************************
    CmdMovimentoFirst.Left = 100
    CmdMovimentoFirst.Top = 500
    CmdMovimentoFirst.Height = 300
    CmdMovimentoFirst.Width = 300
    '****************************************************************************************************************************
    CmdMovimentoPrevious.Left = 100
    CmdMovimentoPrevious.Top = 800
    CmdMovimentoPrevious.Height = 300
    CmdMovimentoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdMovimentoNext.Left = 100
    CmdMovimentoNext.Top = 1100
    CmdMovimentoNext.Height = 300
    CmdMovimentoNext.Width = 300
    '****************************************************************************************************************************
    CmdMovimentoLast.Left = 100
    CmdMovimentoLast.Top = 1400
    CmdMovimentoLast.Height = 300
    CmdMovimentoLast.Width = 300
    '****************************************************************************************************************************
    CmdMovimentoScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollMovimento_Change()
    '****************************************************************************************************************************
    '********************************************* MOVIMENTO ********************************************************************
    '****************************************************************************************************************************
    FraMovimentoNavega.Left = -ScrollMovimento.Value
    FraMovimentoDados.Left = -ScrollMovimento.Value
End Sub
Private Sub Botao_Gravar()
    If TxtProduto = "" Then TxtProduto.SetFocus: Exit Sub
    Gravar.Enabled = True
    Gravar.SetFocus
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdImportar" Then
        On Error Resume Next
        FrmLivEstGemsEfetEstoque.Show
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtProduto.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtProduto.SetFocus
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
        OptProduto.Visible = True
        OptEspecie.Visible = True
        Navega.Visible = True
        OptProduto.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmRelLivEstMovimento.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProduto.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
10
    Gravar.Enabled = False
    TxtProduto.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtProduto_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtProduto.SelStart = 0
    TxtProduto.SelLength = Len(TxtProduto)
    TxtProduto.BackColor = &H80000016
End Sub
Private Sub TxtProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProduto = ""
        FocoPoint = True
        Set Foco = Me.TxtProduto
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtProduto = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        DescricaoProduto
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    '****************************************************************************************************************************
    If TxtProduto <> "" Then
        TxtProduto = PFormat(TxtProduto, "#####-#")
        CriarTabelaTmp
    End If
    '****************************************************************************************************************************
    TxtProduto.BackColor = &H80000005
    MensStatusBar ""
    If TxtProduto = "" Then Exit Sub
    SQL = "SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtProduto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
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
            TxtProduto.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub DescricaoProduto()
    If TxtProduto = "" Then TxtProduto.SetFocus
    TxtProduto = PFormat(TxtProduto, "#####-#")
    SQL = "SELECT * FROM CadProduto WHERE Codigo = " + MSqlStr(TxtProduto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Produto = TxtProduto
        Descricao = TblCons("Nome")
    Else
        LblProdutoDescricao.Caption = ""
        Exit Sub
    End If
    Set TblCons = Nothing
    Limpa_Campos
    TxtProduto = Produto
    LblProdutoDescricao.Caption = Descricao
    Ler_Tabela
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtProduto = "" Then Exit Sub
    For A = 0 To 17
        TxtGridMovimento(A) = ""
    Next A
    Botao_Gravar
End Sub
'*********************************************************************************************************************************
'************************************************** MOVIMENTO ********************************************************************
'*********************************************************************************************************************************
Private Sub CmdMovimento_GotFocus(Index As Integer)
    ScrollMovimento.Value = 0
    FraMovimentoNavega.Left = 0
End Sub
Private Sub CmdMovimento_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdMovimento_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdMovimento(Index).SetFocus
End Sub
Private Sub CmdMovimento_Click(Index As Integer)
    If TxtProduto = "" Then Exit Sub
    If ColunaMovimentoSel = "" Then ColunaMovimentoSel = "Registro"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Registro As " + DBGridMovimento.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Data As " + DBGridMovimento.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Inicial As " + DBGridMovimento.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.InicialCm As " + DBGridMovimento.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Inicialtotal As " + DBGridMovimento.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Tipo As " + DBGridMovimento.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Quantidade As " + DBGridMovimento.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Unitario As " + DBGridMovimento.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Ipi As " + DBGridMovimento.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Icms As " + DBGridMovimento.Columns(9).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Piscofins As " + DBGridMovimento.Columns(10).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.SegFrete As " + DBGridMovimento.Columns(11).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Custo As " + DBGridMovimento.Columns(12).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Custototal As " + DBGridMovimento.Columns(13).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Final As " + DBGridMovimento.Columns(14).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.FinalCm As " + DBGridMovimento.Columns(15).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Finaltotal As " + DBGridMovimento.Columns(16).DataField + " , " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp.Gems As " + DBGridMovimento.Columns(17).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivEstMovimentoTmp"
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaMovimentoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaMovimentoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivEstMovimentoTmp.Registro"
        Else
            SQL = SQL + " ORDER BY LivEstMovimentoTmp.Registro"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivEstMovimento.Close
        On Error GoTo 0
        TblGridLivEstMovimento.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridMovimento.DataSource = TblGridLivEstMovimento
        If Not (TblGridLivEstMovimento.EOF) Then TblGridLivEstMovimento.MoveFirst
        '************************************************************************************************************************
        CmdMovimentoDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridMovimento(0) = "" Then
        TxtGridMovimento(0).SetFocus
        Exit Sub
    End If
    If TxtGridMovimento(0) = "" Then TxtGridMovimento(0).SetFocus: Exit Sub
    If TxtGridMovimento(1) = "" Then TxtGridMovimento(1).SetFocus: Exit Sub
    If TxtGridMovimento(2) = "" Then TxtGridMovimento(2).SetFocus: Exit Sub
    If TxtGridMovimento(3) = "" Then TxtGridMovimento(3).SetFocus: Exit Sub
    If TxtGridMovimento(4) = "" Then TxtGridMovimento(4).SetFocus: Exit Sub
    If TxtGridMovimento(5) = "" Then TxtGridMovimento(5).SetFocus: Exit Sub
    If TxtGridMovimento(6) = "" Then TxtGridMovimento(6).SetFocus: Exit Sub
    If TxtGridMovimento(7) = "" Then TxtGridMovimento(7).SetFocus: Exit Sub
    If TxtGridMovimento(8) = "" Then TxtGridMovimento(8).SetFocus: Exit Sub
    If TxtGridMovimento(9) = "" Then TxtGridMovimento(9).SetFocus: Exit Sub
    If TxtGridMovimento(10) = "" Then TxtGridMovimento(10).SetFocus: Exit Sub
    If TxtGridMovimento(11) = "" Then TxtGridMovimento(11).SetFocus: Exit Sub
    If TxtGridMovimento(12) = "" Then TxtGridMovimento(12).SetFocus: Exit Sub
    If TxtGridMovimento(13) = "" Then TxtGridMovimento(13).SetFocus: Exit Sub
    If TxtGridMovimento(14) = "" Then TxtGridMovimento(14).SetFocus: Exit Sub
    If TxtGridMovimento(15) = "" Then TxtGridMovimento(15).SetFocus: Exit Sub
    If TxtGridMovimento(16) = "" Then TxtGridMovimento(16).SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para as Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivEstMovimentoTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtGridMovimento(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivEstMovimentoTmp (" + Chr(13)
        SQL = SQL + " Empresa" + ", " + Chr(13)
        SQL = SQL + " Produto" + ", " + Chr(13)
        SQL = SQL + " Registro" + ", " + Chr(13)
        SQL = SQL + " Data" + ", " + Chr(13)
        SQL = SQL + " Inicial" + ", " + Chr(13)
        SQL = SQL + " Inicialcm" + ", " + Chr(13)
        SQL = SQL + " Inicialtotal" + ", " + Chr(13)
        SQL = SQL + " Tipo" + ", " + Chr(13)
        SQL = SQL + " Quantidade" + ", " + Chr(13)
        SQL = SQL + " Unitario" + ", " + Chr(13)
        SQL = SQL + " Ipi" + ", " + Chr(13)
        SQL = SQL + " Icms" + ", " + Chr(13)
        SQL = SQL + " Piscofins" + ", " + Chr(13)
        SQL = SQL + " SegFrete" + ", " + Chr(13)
        SQL = SQL + " Custo" + ", " + Chr(13)
        SQL = SQL + " Custototal" + ", " + Chr(13)
        SQL = SQL + " Final" + ", " + Chr(13)
        SQL = SQL + " Finalcm" + ", " + Chr(13)
        SQL = SQL + " Finaltotal" + ", " + Chr(13)
        SQL = SQL + " Gems" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtProduto) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridMovimento(0)) + ", " + Chr(13)
        SQL = SQL + MsqlDat(TxtGridMovimento(1)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(2)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(3)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridMovimento(4)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(5)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(6)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(7)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(8)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(9)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(10)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(11)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(12)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(13)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(14)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(15)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(16)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridMovimento(17)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayMovimento
    '****************************************************************************************************************************
    For A = 0 To 17
        TxtGridMovimento(A) = ""
    Next A
    TxtGridMovimento(0).SetFocus
End Sub
Private Sub DisplayMovimento()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Registro As " + DBGridMovimento.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Data As " + DBGridMovimento.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Inicial As " + DBGridMovimento.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.InicialCm As " + DBGridMovimento.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Inicialtotal As " + DBGridMovimento.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Tipo As " + DBGridMovimento.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Quantidade As " + DBGridMovimento.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Unitario As " + DBGridMovimento.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Ipi As " + DBGridMovimento.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Icms As " + DBGridMovimento.Columns(9).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Piscofins As " + DBGridMovimento.Columns(10).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.SegFrete As " + DBGridMovimento.Columns(11).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Custo As " + DBGridMovimento.Columns(12).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Custototal As " + DBGridMovimento.Columns(13).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Final As " + DBGridMovimento.Columns(14).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.FinalCm As " + DBGridMovimento.Columns(15).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Finaltotal As " + DBGridMovimento.Columns(16).DataField + " , " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp.Gems As " + DBGridMovimento.Columns(17).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivEstMovimentoTmp"
    SQL = SQL + " ORDER BY LivEstMovimentoTmp.Registro"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivEstMovimento.Close
    On Error GoTo 0
    TblGridLivEstMovimento.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridMovimento.DataSource = TblGridLivEstMovimento
    If Not (TblGridLivEstMovimento.EOF) Then TblGridLivEstMovimento.MoveLast
    '****************************************************************************************************************************
    CmdMovimentoScroll.Min = 1
    If TblGridLivEstMovimento.RecordCount > 2 Then
        CmdMovimentoScroll.Max = TblGridLivEstMovimento.RecordCount
    Else
        CmdMovimentoScroll.Max = 2
    End If
    CmdMovimentoScroll.Value = CmdMovimentoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovimentoFirst_Click()
    On Error Resume Next
    If Not (TblGridLivEstMovimento.EOF) Then TblGridLivEstMovimento.MoveFirst
    CmdMovimentoFirst.SetFocus
    '****************************************************************************************************************************
    CmdMovimentoScroll.Min = 1
    CmdMovimentoScroll.Value = 1
    CmdMovimentoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovimentoPrevious_Click()
    On Error Resume Next
    If Not TblGridLivEstMovimento.BOF Then TblGridLivEstMovimento.MovePrevious
    If DBGridMovimento.Row < 0 Then TblGridLivEstMovimento.MoveFirst
    CmdMovimentoPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdMovimentoScroll.Value > CmdMovimentoScroll.Min Then CmdMovimentoScroll.Value = CmdMovimentoScroll.Value - 1
    CmdMovimentoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovimentoNext_Click()
    On Error Resume Next
    If Not TblGridLivEstMovimento.EOF Then TblGridLivEstMovimento.MoveNext
    If DBGridMovimento.Row < 0 Then TblGridLivEstMovimento.MoveLast
    CmdMovimentoNext.SetFocus
    '****************************************************************************************************************************
    If CmdMovimentoScroll.Value > CmdMovimentoScroll.Min Then CmdMovimentoScroll.Value = CmdMovimentoScroll.Value + 1
    CmdMovimentoDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovimentoLast_Click()
    On Error Resume Next
    If Not (TblGridLivEstMovimento.EOF) Then TblGridLivEstMovimento.MoveLast
    CmdMovimentoLast.SetFocus
    '****************************************************************************************************************************
    CmdMovimentoScroll.Min = 1
    CmdMovimentoScroll.Value = CmdMovimentoScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdMovimentoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivEstMovimento.EOF) Then TblGridLivEstMovimento.MoveFirst
    For A = 1 To CmdMovimentoScroll.Value - 1
        If Not TblGridLivEstMovimento.EOF Then TblGridLivEstMovimento.MoveNext
    Next A
    If DBGridMovimento.Row < 0 Then TblGridLivEstMovimento.MoveLast
    CmdMovimentoDisp
End Sub
Private Sub CmdMovimentoDisp()
    On Error Resume Next
    ColunaMovimentoSel = DBGridMovimento.Columns(DBGridMovimento.SelStartCol).DataField
    CmdMovimento(2).ToolTipText = "Classificar por " + ColunaMovimentoSel
    On Error Resume Next
    For A = 0 To 17
        TxtGridMovimento(A) = DBGridMovimento.Columns(A)
    Next A
End Sub
Private Sub DBGridMovimento_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaMovimentoSel = DBGridMovimento.Columns(DBGridMovimento.SelStartCol).DataField
    CmdMovimento(2).ToolTipText = "Classificar por " + ColunaMovimentoSel
    On Error Resume Next
    For A = 0 To 17
        TxtGridMovimento(A) = DBGridMovimento.Columns(A)
    Next A
    TxtGridMovimento(0).SetFocus
End Sub
Private Sub TxtGridMovimento_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    TxtGridMovimento(Index).SelStart = 0
    TxtGridMovimento(Index).SelLength = Len(TxtGridMovimento(Index))
    TxtGridMovimento(Index).BackColor = &H80000016
    If Index = 0 Then
        If TxtGridMovimento(Index) = "" Then TxtGridMovimento(Index) = PSqlRegTimer
    End If
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridMovimento(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollMovimento.Value = ScrollPosicao
    FraMovimentoNavega.Left = -ScrollMovimento.Value
End Sub
Private Sub TxtGridMovimento_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridMovimento_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridMovimento(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 16 Then
            CmdMovimento(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridMovimento_LostFocus(Index As Integer)
    Dim Masc(17) As String
    Masc(0) = ""                        'Registro
    Masc(1) = "##/##/####"              'Data
    Masc(2) = "99999#.###"              'Inicial
    Masc(3) = "9999999999#.####"        'Inicialcm
    Masc(4) = "9999999999#.####"        'Inicialtotal
    Masc(5) = ""                        'Tipo
    Masc(6) = "9999999#,###"            'Quantidade
    Masc(7) = "9999999999#,####"        'Unitario
    Masc(8) = "9999999999#,####"        'Ipi
    Masc(9) = "9999999999#,####"        'Icms
    Masc(10) = "9999999999#,####"        'Piscofins
    Masc(11) = "9999999999#,####"       'SegFrete
    Masc(12) = "9999999999#,####"       'Custo
    Masc(13) = "9999999999#,####"       'Custototal
    Masc(14) = "9999999#,###"           'Final
    Masc(15) = "9999999999#,####"       'Finalcm
    Masc(16) = "9999999999#,####"       'Finaltotal
    Masc(17) = "########"               'Gems
    TxtGridMovimento(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridMovimento(0) = "" And FocoPoint = False Then
        For A = 0 To 17
            TxtGridMovimento(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridMovimento(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridMovimento(Index): Mascara: TxtGridMovimento(Index) = MascRet
        End If
        If Index = 0 Then
            If Len(TxtGridMovimento(0)) <> 15 Then TxtGridMovimento(0) = Left(TxtGridMovimento(0) + PSqlRegTimer(15), 15)
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Registro As " + DBGridMovimento.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Data As " + DBGridMovimento.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Inicial As " + DBGridMovimento.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.InicialCm As " + DBGridMovimento.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Inicialtotal As " + DBGridMovimento.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Tipo As " + DBGridMovimento.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Quantidade As " + DBGridMovimento.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Unitario As " + DBGridMovimento.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Ipi As " + DBGridMovimento.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Icms As " + DBGridMovimento.Columns(9).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Piscofins As " + DBGridMovimento.Columns(10).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.SegFrete As " + DBGridMovimento.Columns(11).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Custo As " + DBGridMovimento.Columns(12).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Custototal As " + DBGridMovimento.Columns(13).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Final As " + DBGridMovimento.Columns(14).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.FinalCm As " + DBGridMovimento.Columns(15).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Finaltotal As " + DBGridMovimento.Columns(16).DataField + " , " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Gems As " + DBGridMovimento.Columns(17).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " LivEstMovimentoTmp.Registro = " + MSqlStr(TxtGridMovimento(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 17
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridMovimento(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridMovimento(A): Mascara: TxtGridMovimento(A) = MascRet
                        End If
                    Else
                        TxtGridMovimento(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 17 Then
            TxtGridMovimento(Index) = TblWorkEmp("Empresa") + Mid(TxtGridMovimento(Index), 3)
            SQL = "SELECT Data FROM EstGems " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Registro = " + MSqlStr(TxtGridMovimento(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção"
                TxtGridMovimento(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                If TblCons("Data") < CDate(DataBaseInicial) Or TblCons("Data") > CDate(DataBaseFinal) Then
                    MsgBox "Data da Gems Não Corresponde ao Período", vbExclamation, "Atenção"
                    TxtGridMovimento(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                End If
            End If
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
