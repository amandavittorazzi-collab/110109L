VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmCadProdutoKit 
   Caption         =   "Cadastro de Formação de Kits de Produtos"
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
   Icon            =   "FrmCadProdutoKit.frx":0000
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
      Begin VB.TextBox TxtFator 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5850
         MaxLength       =   13
         TabIndex        =   5
         ToolTipText     =   "Fator de Ajuste de Preços de Vendas "
         Top             =   510
         Width           =   1560
      End
      Begin VB.Frame FraItemPrincipal 
         Caption         =   "FraItemPrincipal"
         Height          =   3105
         Left            =   510
         TabIndex        =   8
         Top             =   1050
         Width           =   10500
         Begin VB.Frame FraItem 
            Caption         =   "FraItem"
            Height          =   2800
            Left            =   100
            TabIndex        =   9
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollItem 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               SmallChange     =   600
               TabIndex        =   14
               Top             =   2340
               Width           =   7400
            End
            Begin VB.Frame FraItemBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   10
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   11
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoKit.frx":1472
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   12
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoKit.frx":178C
               End
               Begin Threed.SSCommand CmdItem 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   13
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoKit.frx":18E6
               End
            End
            Begin VB.Frame FraItemBase 
               Caption         =   "FraItemBase"
               Height          =   2100
               Left            =   680
               TabIndex        =   15
               Top             =   120
               Width           =   9500
               Begin VB.Frame FraItemNavega 
                  Caption         =   "FraItemNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   16
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridItem 
                     Bindings        =   "FrmCadProdutoKit.frx":1E80
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   17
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
                     ColumnCount     =   5
                     BeginProperty Column00 
                        DataField       =   "Codigo"
                        Caption         =   "Codigo"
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
                        DataField       =   "Ean"
                        Caption         =   "Ean"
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
                        DataField       =   "Ean13"
                        Caption         =   "Ean13"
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
                        DataField       =   "Quantidade"
                        Caption         =   "Quantidade"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0"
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
                           ColumnWidth     =   3000,189
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1305,071
                        EndProperty
                        BeginProperty Column03 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1305,071
                        EndProperty
                        BeginProperty Column04 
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
                  TabIndex        =   18
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   4
                     Left            =   1500
                     TabIndex        =   23
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   3
                     Left            =   1215
                     Locked          =   -1  'True
                     TabIndex        =   22
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     Locked          =   -1  'True
                     TabIndex        =   21
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     Locked          =   -1  'True
                     TabIndex        =   20
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridItem 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   19
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.Label LblPratic 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H000000C0&
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "0,00"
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
                     Height          =   315
                     Index           =   1
                     Left            =   2640
                     TabIndex        =   46
                     ToolTipText     =   "Preço Praticado com Fator"
                     Top             =   0
                     Width           =   855
                  End
                  Begin VB.Label LblPratic 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H0080FFFF&
                     BorderStyle     =   1  'Fixed Single
                     Caption         =   "0,00"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   315
                     Index           =   0
                     Left            =   1800
                     TabIndex        =   45
                     ToolTipText     =   "Preço Praticado sem Fator"
                     Top             =   0
                     Width           =   855
                  End
               End
            End
            Begin VB.CommandButton CmdItemFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoKit.frx":1E98
               Style           =   1  'Graphical
               TabIndex        =   24
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoKit.frx":2762
               Style           =   1  'Graphical
               TabIndex        =   25
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoKit.frx":302C
               Style           =   1  'Graphical
               TabIndex        =   26
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdItemLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoKit.frx":38F6
               Style           =   1  'Graphical
               TabIndex        =   27
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdItemScroll 
               Height          =   1335
               Left            =   450
               TabIndex        =   28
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
         Height          =   315
         Left            =   1350
         MaxLength       =   7
         TabIndex        =   2
         Top             =   150
         Width           =   840
      End
      Begin VB.TextBox TxtBarra 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   42
         Top             =   500
         Width           =   2300
      End
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9630
         MaxLength       =   13
         TabIndex        =   7
         Top             =   495
         Width           =   1560
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   29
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
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoKit.frx":41C0
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoKit.frx":4912
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   32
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
         TabIndex        =   33
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoKit.frx":5064
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   34
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoKit.frx":57B6
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   35
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadProdutoKit.frx":5F08
      End
      Begin VB.OptionButton OptProduto 
         Caption         =   "Produto"
         Height          =   195
         Left            =   5535
         TabIndex        =   36
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptBarra 
         Caption         =   "Barra"
         Height          =   195
         Left            =   7360
         TabIndex        =   37
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5400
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
         Left            =   90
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
               Picture         =   "FrmCadProdutoKit.frx":64A2
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":67BE
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":6ADA
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":6DF6
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":76D2
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":79EE
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":7E42
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":8296
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoKit.frx":85B2
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   39
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadProdutoKit.frx":88CC
      End
      Begin VB.Label LblPratcKit 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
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
         Index           =   2
         Left            =   3150
         TabIndex        =   50
         Top             =   4350
         Width           =   1500
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Preço Praticadodo Cadastro :"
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
         Left            =   540
         TabIndex        =   49
         Top             =   4380
         Width           =   2385
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Preço Praticado do Kit sem Fator :"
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
         Left            =   6000
         TabIndex        =   48
         Top             =   4230
         Width           =   2775
      End
      Begin VB.Label LblPratcKit 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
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
         Index           =   0
         Left            =   9100
         TabIndex        =   47
         Top             =   4170
         Width           =   1500
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Fator de Ajuste :"
         Height          =   210
         Left            =   4440
         TabIndex        =   4
         Top             =   570
         Width           =   1200
      End
      Begin VB.Label LblPratcKit 
         Alignment       =   1  'Right Justify
         BackColor       =   &H000000C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0,00"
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
         Height          =   270
         Index           =   1
         Left            =   9100
         TabIndex        =   44
         Top             =   4440
         Width           =   1500
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Preço Praticado do Kit com Fator : "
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
         Left            =   6000
         TabIndex        =   43
         Top             =   4470
         Width           =   2805
      End
      Begin VB.Label LbProdutoDescricao 
         BackColor       =   &H80000005&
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
         Height          =   315
         Left            =   2250
         TabIndex        =   3
         Top             =   150
         Width           =   8955
      End
      Begin VB.Label LblProduto 
         AutoSize        =   -1  'True
         Caption         =   "&Produto :"
         Height          =   210
         Left            =   180
         TabIndex        =   1
         Top             =   150
         Width           =   645
      End
      Begin VB.Label LblDum14 
         AutoSize        =   -1  'True
         Caption         =   "&Dum14 :"
         Height          =   210
         Left            =   180
         TabIndex        =   41
         Top             =   495
         Width           =   585
      End
      Begin VB.Label LblQuantidade 
         AutoSize        =   -1  'True
         Caption         =   "&Quantidade :"
         Height          =   210
         Left            =   8460
         TabIndex        =   6
         Top             =   495
         Width           =   915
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
         TabIndex        =   40
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   38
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
Attribute VB_Name = "FrmCadProdutoKit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblCadProdutoKit As Recordset
Dim TblCadProdutoKitAux As Recordset
Dim Produto As String
Dim TabelaCriada As String
Dim ColunaItemSel As String
'*********************************************************************************************************************************
'************************************************** ITEM *************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridCadProdutoKitItem As Recordset
Attribute TblGridCadProdutoKitItem.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "CadProdutoKitItemTmp"
    IndiceTmp = "Produto,Codigo"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    Set TblGridCadProdutoKitItem = New Recordset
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
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptProduto.Visible = False
    OptBarra.Visible = False
    OptProduto.Value = False
    OptBarra.Value = False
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
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtProduto.Enabled = True
    TxtBarra.Enabled = True
    TxtFator.Enabled = True
    TxtQuantidade.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtProduto.Enabled = False
    TxtBarra.Enabled = False
    TxtFator.Enabled = False
    TxtQuantidade.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblCadProdutoKit.EOF Or TblCadProdutoKit.BOF Then Exit Sub
    Limpa_Campos
    SQL = " SELECT * FROM CadProdutoKit WHERE Produto = " + AspTip + TblCadProdutoKit("Produto") + AspTip
    Set TblCadProdutoKitAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadProdutoKitAux("Produto"))) Then TxtProduto = Trim(TblCadProdutoKitAux("Produto")) Else TxtProduto = ""
    If Not (IsNull(TblCadProdutoKitAux("Barra"))) Then TxtBarra = Trim(TblCadProdutoKitAux("Barra")) Else TxtBarra = ""
    If Not (IsNull(TblCadProdutoKitAux("Fator"))) Then MascTip = "999999#,####": MascCpo = TblCadProdutoKitAux("Fator"): Mascara: TxtFator = MascRet
    If Not (IsNull(TblCadProdutoKitAux("Quantidade"))) Then MascTip = "99999999#,###": MascCpo = TblCadProdutoKitAux("Quantidade"): Mascara: TxtQuantidade = MascRet
    Produto = TxtProduto
    BarraProduto
    DispLblNavegacao
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
     If MVal(TxtFator) = 0 Then
       TxtFator = "1,0000"
    End If
    '****************************************************************************************************************************
    DisplayItem
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtProduto Then Exit Sub
    TabelaCriada = TxtProduto
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoKitItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoKitItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadProdutoKitItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Produto = " + AspTip + TxtProduto + AspTip + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub DispLblNavegacao()
    If TxtProduto <> "" Then
        LblNavegacao = TxtProduto + " " + LbProdutoDescricao
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtProduto = "" Then Exit Sub
    Botao_Gravar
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Produto": CpoTxt(NCpo) = TxtProduto: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Barra": CpoTxt(NCpo) = TxtBarra: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fator": CpoTxt(NCpo) = TxtFator: CpoMas(NCpo) = "999999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Quantidade": CpoTxt(NCpo) = TxtQuantidade: CpoMas(NCpo) = "99999999#.###"
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE FROM CadProdutoKitItem WHERE Produto=" + AspTip + TxtProduto + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadProdutoKit WHERE Produto=" + AspTip + TxtProduto + AspTip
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
        SQL = " SELECT Max(Produto) FROM CadProdutoKit"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxProduto = 0
        If Not (TblCons.EOF) Then MaxProduto = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CadProdutoKit WHERE Produto = " + AspTip + TxtProduto + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtProduto) < Val(MaxProduto) Then TxtProduto = MaxProduto
            TxtProduto = CStr(Val(TxtProduto) + 1)
            TxtProduto = PFormat(TxtProduto, "#####-#")
            CpoTxt(1) = TxtProduto
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadProdutoKit(" + Chr(13)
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
            '************************************* ITEM *************************************************************************
            '********************************************************************************************************************
            SQL = "UPDATE CadProdutoKitItemTmp SET Produto = " + AspTip + TxtProduto + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        '***************************************** ITEM *************************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoKitItem "
        SQL = SQL + " SELECT * FROM CadProdutoKitItemTmp WHERE Produto=" + AspTip + TxtProduto + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadProdutoKit SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Produto=" + MSqlStr(Produto)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO CadProdutoKitItem "
        SQL = SQL + " SELECT * FROM CadProdutoKitItemTmp WHERE Produto=" + AspTip + TxtProduto + AspTip
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    GoTo ExitSub
Integridade:
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção !!!"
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
    TxtProduto = ""
    TxtBarra = ""
    TxtFator = ""
    TxtQuantidade = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    LbProdutoDescricao.Caption = ""
    FocoPoint = False
    TxtProduto.BackColor = &H80000005
    LblPratic(0).Caption = ""
    LblPratic(1).Caption = ""
    LblPratcKit(0).Caption = ""
    LblPratcKit(1).Caption = ""
    LblPratcKit(2).Caption = ""
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    ScrollItem = 0
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
    For A = 0 To 1
       LblPratic(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoKitItemTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoKitItem.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoKitItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridCadProdutoKitItem
    '****************************************************************************************************************************
End Sub
Private Sub Botao_Gravar()
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + AspTip + UCase("CadProdutoKit") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER =" + MSqlStr(UCase(CaminhoOracle))
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " NULLABLE = " + MSqlStr("N") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For Each Controle In Me
                If TypeOf Controle Is TextBox Then
                    If UCase(Controle.Name) = UCase("Txt" + TblCons("Coluna")) Then
                        If Controle = "" Then Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                    End If
                End If
            Next
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
     If TxtProduto = "" Then TxtProduto.SetFocus: Exit Sub
     If TxtBarra = "" Then TxtBarra.SetFocus: Exit Sub
     If MVal(TxtFator) = 0 Then TxtFator = "1,0000"
     If MVal(TxtQuantidade) = 0 Then TxtQuantidade = "1,0000"
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM  CadProdutoKitItemTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        CmdItem(0).SetFocus
        Set TblCons = Nothing
        MsgBox "OBRIGATÓRIO EXISTIR PELO MENOS UM ITEM  ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    Set TblCons = Nothing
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
        TxtProduto.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtProduto.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtProduto.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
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
        OptBarra.Visible = True
        Navega.Visible = True
        DoEvents
        OptProduto.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadProdutoKit.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadProdutoKit"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProdutoKit.Show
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
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Produto <> TxtProduto Then
            SQL = " SELECT Produto FROM CadCadProdutoKit WHERE Produto = " + AspTip + TxtProduto + AspTip
            Set TblCadProdutoKit = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadProdutoKit.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtProduto.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptProduto_Click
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
    TxtProduto.SetFocus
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
    TblCadProdutoKit.MoveFirst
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
    If TblCadProdutoKit.BOF Then Exit Sub
    TblCadProdutoKit.MovePrevious
    If TblCadProdutoKit.BOF Then Exit Sub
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
    If TblCadProdutoKit.EOF Then Exit Sub
    TblCadProdutoKit.MoveNext
    If TblCadProdutoKit.EOF Then Exit Sub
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
    TblCadProdutoKit.MoveLast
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
    Navega.SelStart = TblCadProdutoKit.AbsolutePosition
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
    TblCadProdutoKit.MoveFirst
    TblCadProdutoKit.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptProduto_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM CadProdutoKit"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Produto FROM CadProdutoKit ORDER BY Produto"
    Set TblCadProdutoKit = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoKit.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptBarra_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = " SELECT Count(*) FROM CadProdutoKit"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Produto FROM CadProdutoKit ORDER BY Barra"
    Set TblCadProdutoKit = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoKit.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtProduto_GotFocus()
    MensStatusBar "[F1]-Grid [F5]-Produtos"
    TxtProduto.SelStart = 0
    TxtProduto.SelLength = Len(TxtProduto)
    TxtProduto.BackColor = &H80000016
End Sub
Private Sub TxtProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtProduto = ""
        FocoPoint = True
        Set Foco = Me.TxtProduto
        FrmGridCadProdutoKit.Show
    End If
    If KeyCode = vbKeyF5 Then
        TxtProduto = ""
        FocoPoint = True
        Set Foco = Me.TxtProduto
        FrmGridCadProduto.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtProduto_LostFocus()
    TxtProduto.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtProduto = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtProduto = "" Then Exit Sub
    TxtProduto = PFormat(TxtProduto, "#####-#")
    BarraProduto
    SQL = " SELECT Produto FROM CadProdutoKit WHERE Produto = " + AspTip + TxtProduto + AspTip
    Set TblCadProdutoKit = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProdutoKit.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            BarraProduto
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Screen.MousePointer = 0
            Limpa_Campos
            TxtProduto.SetFocus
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
            MsgBox "Não Cadastrado como Kit", vbExclamation, "Atenção !!!"
            TxtProduto = ""
            LbProdutoDescricao = ""
            TxtBarra = ""
            TxtFator = ""
            TxtQuantidade = ""
            TxtProduto.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub BarraProduto()
    SQL = " SELECT * FROM CadProduto WHERE Codigo = " + AspTip + TxtProduto + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LbProdutoDescricao.Caption = " " + TblCons("Nome") + "       EAN :  " + TblCons("Ean13") + "         " + TblCons("Ean13")
        TxtBarra = TblCons("Dum14")
        Set TblCons = Nothing
    Else
        LbProdutoDescricao.Caption = ""
        If TxtProduto <> "" Then
            MsgBox "Não Cadastrado no Cadastro de Produto", vbExclamation, "Atenção !!!"
            TxtProduto.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBarra_GotFocus()
    TxtBarra.SelStart = 0
    TxtBarra.SelLength = Len(TxtBarra)
    TxtBarra.BackColor = &H80000016
End Sub
Private Sub TxtBarra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBarra_LostFocus()
    TxtBarra.BackColor = &H80000005
End Sub
Private Sub TxtFator_GotFocus()
    TxtFator.SelStart = 0
    TxtFator.SelLength = Len(TxtFator)
    TxtFator.BackColor = &H80000016
End Sub
Private Sub TxtFator_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFator_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdItem(0).SetFocus
        '****************************************************************************************************************************
        DisplayItem
        '****************************************************************************************************************************
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFator_LostFocus()
    TxtFator.BackColor = &H80000005
    If Len(TxtFator) <> 0 Then
        MascTip = "999#,####": MascCpo = TxtFator: Mascara: TxtFator = MascRet
    End If
    If MVal(TxtFator) = 0 Then
       TxtFator = "1,0000"
    End If
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
End Sub
Private Sub TxtQuantidade_GotFocus()
    If TxtProduto <> "" And TxtQuantidade = "" Then
       TxtQuantidade = "1,000"
    End If
    TxtQuantidade.SelStart = 0
    TxtQuantidade.SelLength = Len(TxtQuantidade)
    TxtQuantidade.BackColor = &H80000016
End Sub
Private Sub TxtQuantidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdItem(0).SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQuantidade_LostFocus()
    TxtQuantidade.BackColor = &H80000005
    If Len(TxtQuantidade) <> 0 Then
        MascTip = "99999999#,###": MascCpo = TxtQuantidade: Mascara: TxtQuantidade = MascRet
    End If
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* ITEM *************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollItem.Min = 0
    ScrollItem.Value = 0
    ScrollItem.Max = 0
    For A = 0 To 4
        TxtGridItem(A).Alignment = DBGridItem.Columns(A).Alignment
        TxtGridItem(A).Top = 0
        TxtGridItem(A).Left = PosL
        TxtGridItem(A).Width = DBGridItem.Columns(A).Width
        ScrollItem.Max = ScrollItem.Max + DBGridItem.Columns(A).Width
        PosL = PosL + DBGridItem.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    For A = 0 To 1
        LblPratic(A).Top = 0
        LblPratic(A).Left = PosL
        ScrollItem.Max = ScrollItem.Max + LblPratic(A).Width
        PosL = PosL + LblPratic(A).Width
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
'*********************************************************************************************************************************
'************************************************** ITEM *************************************************************************
'*********************************************************************************************************************************
Private Sub CmdItem_GotFocus(Index As Integer)
    ScrollItem.Value = 0
    FraItemNavega.Left = 0
End Sub
Private Sub CmdItem_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If ColunaItemSel = "" Then ColunaItemSel = "Codigo"
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " CadProdutoKitItemTmp.Codigo AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Nome AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Ean AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.Ean13 AS " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " CadProdutoKitItemTmp.Quantidade AS " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " CadProdutoKitItemTmp" + " ," + Chr(13)
        SQL = SQL + " CadProduto"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " CadProdutoKitItemTmp.Codigo = CadProduto.Codigo " + Chr(13)
        SQL = SQL + " ORDER BY CadProdutoKitItemTmp.Codigo"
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
            SQL = SQL + " ORDER BY " + ColClass + ",CadProdutoKitItemTmp.Codigo"
        Else
            SQL = SQL + " ORDER BY CadProdutoKitItemTmp.Codigo"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridCadProdutoKitItem.Close
        On Error GoTo 0
        TblGridCadProdutoKitItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridItem.DataSource = TblGridCadProdutoKitItem
        If Not (TblGridCadProdutoKitItem.EOF) Then TblGridCadProdutoKitItem.MoveFirst
        '************************************************************************************************************************
        CmdItemDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridItem(0) = "" Then
        TxtGridItem(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridItem(0) = "" Then TxtGridItem(0).SetFocus: Exit Sub
    If TxtGridItem(1) = "" Then TxtGridItem(1).SetFocus: Exit Sub
    If TxtGridItem(2) = "" Then TxtGridItem(2) = "0000000000000"
    If TxtGridItem(3) = "" Then TxtGridItem(3) = "0000000000000"
    If TxtGridItem(4) = "" Then TxtGridItem(4).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoKitItemTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = " INSERT INTO CadProdutoKitItemTmp (" + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "Quantidade" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + AspTip + TxtProduto + AspTip + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridItem(0)) + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridItem(4)) + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayItem
    '****************************************************************************************************************************
    For A = 0 To 4
        TxtGridItem(A) = ""
    Next A
    For A = 0 To 1
        LblPratic(A) = ""
    Next A
    TxtGridItem(0).SetFocus
End Sub
Private Sub DisplayItem()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoKitItemTmp.Codigo AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Nome AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Ean AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.Ean13 AS " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoKitItemTmp.Quantidade AS " + DBGridItem.Columns(4).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoKitItemTmp" + " ," + Chr(13)
    SQL = SQL + " CadProduto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoKitItemTmp.Codigo = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoKitItemTmp.Codigo"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridCadProdutoKitItem.Close
    On Error GoTo 0
    TblGridCadProdutoKitItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridItem.DataSource = TblGridCadProdutoKitItem
    If Not (TblGridCadProdutoKitItem.EOF) Then TblGridCadProdutoKitItem.MoveLast
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    If TblGridCadProdutoKitItem.RecordCount > 2 Then
        CmdItemScroll.Max = TblGridCadProdutoKitItem.RecordCount
    Else
        CmdItemScroll.Max = 2
    End If
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
    TotalItem = 0
    TotalItemFat = 0
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Quantidade" + Chr(13)
    SQL = SQL + " FROM CadProdutoKitItemTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************
            PrecoVenda = VerificarPrecoVenda(TblCons("Codigo"), TblWorkEmp("Empresa"), TblWorkEmp("Data"))
            '********************************************************************************************************
            TotalItem = TotalItem + Round(TblCons("Quantidade") * PrecoVenda, 2)
            TotalItemFat = TotalItemFat + Round(TblCons("Quantidade") * PrecoVenda * MVal(TxtFator), 2)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '*****************************************************************************************************************
    LblPratcKit(0).Caption = MFormat(TotalItem, "999999#,##")
    LblPratcKit(1).Caption = MFormat(TotalItemFat, "999999#,##")
    LblPratcKit(2).Caption = MFormat(VerificarPrecoVenda(TxtProduto, TblWorkEmp("Empresa"), TblWorkEmp("Data")), "999999#,##")
    '*****************************************************************************************************************
    If TxtGridItem(0) <> "" Then
        LblPratic(0) = MFormat(VerificarPrecoVenda(TxtGridItem(0), TblWorkEmp("Empresa"), TblWorkEmp("Data")), "99999#,##")
        LblPratic(1) = MFormat(Round(MVal(LblPratic(0)) * MVal(TxtFator), 2), "99999#,##")
    End If
    '*****************************************************************************************************************
End Sub
Private Sub CmdItemFirst_Click()
    On Error Resume Next
    If Not (TblGridCadProdutoKitItem.EOF) Then TblGridCadProdutoKitItem.MoveFirst
    CmdItemFirst.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoKitItem.BOF Then TblGridCadProdutoKitItem.MovePrevious
    If DBGridItem.Row < 0 Then TblGridCadProdutoKitItem.MoveFirst
    CmdItemPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value - 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemNext_Click()
    On Error Resume Next
    If Not TblGridCadProdutoKitItem.EOF Then TblGridCadProdutoKitItem.MoveNext
    If DBGridItem.Row < 0 Then TblGridCadProdutoKitItem.MoveLast
    CmdItemNext.SetFocus
    '****************************************************************************************************************************
    If CmdItemScroll.Value > CmdItemScroll.Min Then CmdItemScroll.Value = CmdItemScroll.Value + 1
    CmdItemDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemLast_Click()
    On Error Resume Next
    If Not (TblGridCadProdutoKitItem.EOF) Then TblGridCadProdutoKitItem.MoveLast
    CmdItemLast.SetFocus
    '****************************************************************************************************************************
    CmdItemScroll.Min = 1
    CmdItemScroll.Value = CmdItemScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdItemScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCadProdutoKitItem.EOF) Then TblGridCadProdutoKitItem.MoveFirst
    For A = 1 To CmdItemScroll.Value - 1
        If Not TblGridCadProdutoKitItem.EOF Then TblGridCadProdutoKitItem.MoveNext
    Next A
    If DBGridItem.Row < 0 Then TblGridCadProdutoKitItem.MoveLast
    CmdItemDisp
End Sub
Private Sub CmdItemDisp()
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 4
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    '********************************************************************************************************
    If TxtGridItem(0) <> "" Then
        LblPratic(0) = MFormat(VerificarPrecoVenda(TxtGridItem(0), TblWorkEmp("Empresa"), TblWorkEmp("Data")), "99999#,##")
        LblPratic(1) = MFormat(Round(MVal(LblPratic(0)) * MVal(TxtFator), 2), "99999#,##")
    End If
    '********************************************************************************************************
End Sub
Private Sub DBGridItem_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaItemSel = DBGridItem.Columns(DBGridItem.SelStartCol).DataField
    CmdItem(2).ToolTipText = "Classificar por " + ColunaItemSel
    On Error Resume Next
    For A = 0 To 4
        TxtGridItem(A) = DBGridItem.Columns(A)
    Next A
    '********************************************************************************************************
    If TxtGridItem(0) <> "" Then
        LblPratic(0) = MFormat(VerificarPrecoVenda(TxtGridItem(0), TblWorkEmp("Empresa"), TblWorkEmp("Data")), "99999#,##")
        LblPratic(1) = MFormat(Round(MVal(LblPratic(0)) * MVal(TxtFator), 2), "99999#,##")
    End If
    '********************************************************************************************************
    TxtGridItem(0).SetFocus
End Sub
Private Sub TxtGridItem_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
        If Index = 0 Then TxtGridItem(4).SetFocus: Exit Sub
        If Index = 4 Then
            CmdItem(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridItem_LostFocus(Index As Integer)
    Dim Masc(5) As String
    Masc(0) = "#####-#"                 'Codigo
    Masc(1) = ""                        'Nome
    Masc(2) = "#############"           'Ean
    Masc(3) = "#############"           'Ean13
    Masc(4) = "999999#,####"            'Quantidade
    TxtGridItem(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridItem(0) = "" And FocoPoint = False Then
        For A = 0 To 4
            TxtGridItem(A) = ""
        Next A
        For A = 0 To 1
           LblPratic(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridItem(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridItem(Index): Mascara: TxtGridItem(Index) = MascRet
        End If
        If Index = 0 Then
           If TxtGridItem(Index) = TxtProduto Then
                MsgBox "Não Pode Ser o Mesmo Código do Cabeça", vbExclamation, "Atenção !!!"
                TxtGridItem(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
           End If
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoKitItemTmp.Codigo AS " + DBGridItem.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Nome AS " + DBGridItem.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Ean AS " + DBGridItem.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.Ean13 AS " + DBGridItem.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoKitItemTmp.Quantidade AS " + DBGridItem.Columns(4).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoKitItemTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoKitItemTmp.Codigo = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoKitItemTmp.Codigo = " + MSqlStr(TxtGridItem(Index))        'Não Excluir Localização do Item no Tmp
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 4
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
                SQL = " SELECT Nome,Ean,Ean13 FROM CadProduto " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + MSqlStr(TxtGridItem(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                    TxtGridItem(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridItem(Index + 1) = TblCons("Nome")
                    TxtGridItem(Index + 2) = TblCons("Ean13")
                    TxtGridItem(Index + 3) = MNull(TblCons("Ean"))
                End If
            End If
            Set TblCons = Nothing
            '********************************************************************************************************
            If TxtGridItem(0) <> "" Then
                LblPratic(0) = MFormat(VerificarPrecoVenda(TxtGridItem(0), TblWorkEmp("Empresa"), TblWorkEmp("Data")), "99999#,##")
                LblPratic(1) = MFormat(Round(MVal(LblPratic(0)) * MVal(TxtFator), 2), "99999#,##")
            End If
            '********************************************************************************************************
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
