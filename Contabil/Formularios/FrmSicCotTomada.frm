VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmSicCotTomada 
   AutoRedraw      =   -1  'True
   Caption         =   "Tomada de Preços de Cotações"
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
   Icon            =   "FrmSicCotTomada.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6000
      Left            =   60
      TabIndex        =   9
      Top             =   360
      Width           =   11355
      Begin VB.Frame FraFornecedor 
         Height          =   6195
         Left            =   3930
         TabIndex        =   0
         Top             =   720
         Width           =   11535
         Begin VB.TextBox TxtFornecedor 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2000
            Locked          =   -1  'True
            MaxLength       =   7
            TabIndex        =   3
            Top             =   1800
            Width           =   1230
         End
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Cancelar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1695
            Left            =   5880
            Picture         =   "FrmSicCotTomada.frx":06EA
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   3780
            Width           =   5000
         End
         Begin VB.CommandButton CmdOk 
            Caption         =   "&Ok"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1695
            Left            =   570
            Picture         =   "FrmSicCotTomada.frx":0FB4
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   3780
            Width           =   5000
         End
         Begin VB.TextBox TxtCnpjCpf 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6090
            TabIndex        =   2
            Top             =   1200
            Width           =   3590
         End
         Begin VB.TextBox TxtSenha 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   26.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            IMEMode         =   3  'DISABLE
            Left            =   7200
            PasswordChar    =   "*"
            TabIndex        =   6
            ToolTipText     =   "Digite a senha"
            Top             =   2300
            Width           =   2465
         End
         Begin VB.Label LblFornecedorDescricao 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3280
            TabIndex        =   4
            Top             =   1800
            Width           =   6400
         End
         Begin VB.Label LblFornecedor 
            AutoSize        =   -1  'True
            Caption         =   "&Cnpj/Cpf do Fornecedor :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2000
            TabIndex        =   1
            Top             =   1200
            Width           =   3825
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "&Senha:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2000
            TabIndex        =   5
            Top             =   2500
            Width           =   1065
         End
      End
      Begin VB.Frame FraTomadaPrincipal 
         Caption         =   "FraTomadaPrincipal"
         Height          =   3105
         Left            =   450
         TabIndex        =   13
         Tag             =   "TabSize"
         Top             =   1260
         Width           =   10500
         Begin VB.Frame FraTomada 
            Caption         =   "FraTomada"
            Height          =   2800
            Left            =   90
            TabIndex        =   14
            Top             =   210
            Width           =   10300
            Begin VB.HScrollBar ScrollTomada 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               Min             =   60
               SmallChange     =   600
               TabIndex        =   18
               Tag             =   "Scroll"
               Top             =   2340
               Value           =   100
               Width           =   7425
            End
            Begin VB.Frame FraTomadaBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   15
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdTomada 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   16
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmSicCotTomada.frx":187E
               End
               Begin Threed.SSCommand CmdTomada 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   17
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmSicCotTomada.frx":1B98
               End
               Begin Threed.SSCommand CmdTomada 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   42
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmSicCotTomada.frx":1CF2
               End
               Begin Threed.SSCommand CmdTomada 
                  Height          =   300
                  Index           =   3
                  Left            =   900
                  TabIndex        =   43
                  ToolTipText     =   "Importar Tomadas de Preço Padrão"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmSicCotTomada.frx":228C
               End
            End
            Begin VB.Frame FraTomadaBase 
               Caption         =   "FraTomadaBase"
               Height          =   2100
               Left            =   700
               TabIndex        =   19
               Top             =   180
               Width           =   9600
               Begin VB.Frame FraTomadaNavega 
                  Caption         =   "FraTomadaNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   20
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridTomada 
                     Bindings        =   "FrmSicCotTomada.frx":23E6
                     Height          =   1420
                     Left            =   120
                     TabIndex        =   21
                     Tag             =   "Grid"
                     Top             =   250
                     Width           =   13200
                     _ExtentX        =   23283
                     _ExtentY        =   2514
                     _Version        =   393216
                     AllowUpdate     =   0   'False
                     BackColor       =   -2147483633
                     BorderStyle     =   0
                     HeadLines       =   1
                     RowHeight       =   16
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
                     ColumnCount     =   10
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
                        DataField       =   "Qtd"
                        Caption         =   "Quant"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,0"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column03 
                        DataField       =   "Conversorunidade"
                        Caption         =   "Un"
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
                        DataField       =   "Qtdmin"
                        Caption         =   "Qtd.Min."
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,0"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column05 
                        DataField       =   "Unitario"
                        Caption         =   "Unitário"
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
                     BeginProperty Column06 
                        DataField       =   "Frete"
                        Caption         =   "Frete"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,0"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     BeginProperty Column07 
                        DataField       =   "Encargos"
                        Caption         =   "Encargos"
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
                        DataField       =   "Total"
                        Caption         =   "Total"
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
                        DataField       =   "DifIcms"
                        Caption         =   "Dif.Icms"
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
                           ColumnWidth     =   794,835
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   4995,213
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   900,284
                        EndProperty
                        BeginProperty Column03 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   299,906
                        EndProperty
                        BeginProperty Column04 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   750,047
                        EndProperty
                        BeginProperty Column05 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column06 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   599,811
                        EndProperty
                        BeginProperty Column07 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   794,835
                        EndProperty
                        BeginProperty Column08 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1005,165
                        EndProperty
                        BeginProperty Column09 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   705,26
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraTomadaDados 
                  Caption         =   "                                                                                           FraTomadaDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   22
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridTomada 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   9
                     Left            =   2940
                     TabIndex        =   32
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   8
                     Left            =   2640
                     Locked          =   -1  'True
                     TabIndex        =   31
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   7
                     Left            =   2355
                     TabIndex        =   30
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   6
                     Left            =   2070
                     TabIndex        =   29
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   5
                     Left            =   1785
                     TabIndex        =   28
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   4
                     Left            =   1500
                     TabIndex        =   27
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   3
                     Left            =   1215
                     Locked          =   -1  'True
                     TabIndex        =   26
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     Locked          =   -1  'True
                     TabIndex        =   25
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     Locked          =   -1  'True
                     TabIndex        =   24
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridTomada 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   23
                     Tag             =   "NoResize"
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdTomadaFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmSicCotTomada.frx":23FE
               Style           =   1  'Graphical
               TabIndex        =   33
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdTomadaPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmSicCotTomada.frx":2CC8
               Style           =   1  'Graphical
               TabIndex        =   34
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdTomadaNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmSicCotTomada.frx":3592
               Style           =   1  'Graphical
               TabIndex        =   35
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdTomadaLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmSicCotTomada.frx":3E5C
               Style           =   1  'Graphical
               TabIndex        =   36
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdTomadaScroll 
               Height          =   1335
               Left            =   420
               TabIndex        =   37
               Top             =   450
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
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1755
         MaxLength       =   10
         TabIndex        =   11
         ToolTipText     =   "Apertar [F1] para verificar Tomadas de Preço em Andamento"
         Top             =   450
         Width           =   1200
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   40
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
            NumListImages   =   10
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":4726
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":4A42
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":4D5E
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":507A
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":5956
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":5C72
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":60C6
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":651A
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":6836
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicCotTomada.frx":6B50
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10530
         TabIndex        =   39
         ToolTipText     =   "EFETIVAR"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   952
         _StockProps     =   78
         Picture         =   "FrmSicCotTomada.frx":742A
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "TODOS OS DADOS DEVERÃO SER INFORMADOS EM UNIDADE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   330
         Left            =   1400
         TabIndex        =   44
         Top             =   5630
         Width           =   8700
      End
      Begin VB.Label LblForn 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   375
         Left            =   510
         TabIndex        =   38
         Top             =   4500
         Width           =   9615
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   480
         TabIndex        =   10
         Top             =   450
         Width           =   690
      End
      Begin VB.Label LblRegistroDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2985
         TabIndex        =   12
         Top             =   450
         Width           =   7905
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   41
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
         NumButtons      =   8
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
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReSize"
            Object.ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
            ImageIndex      =   10
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmSicCotTomada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblSicSocRes As Recordset
Dim TblSicSocResAux As Recordset
Dim Registro As String
Dim SenhaFornecedor As String
Dim TabelaCriada As String
Dim ColunaSel As String
Dim PosicaoAbs As Single
Dim Classif As String
Dim PosAnt As Integer
Dim UltimoLoop As String
'*********************************************************************************************************************************
'************************************************** TOMADA ***********************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridSicSocResTom As Recordset
Attribute TblGridSicSocResTom.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    '********************************************* TOMADA ***********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "SicSocResTomTmp"
    IndiceTmp = "Registro,Produto,Fornecedor"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* TOMADA ***********************************************************************
    '****************************************************************************************************************************
    Set TblGridSicSocResTom = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    PosicionarGrid
    '****************************************************************************************************************************
    FraFornecedor.Left = 0
    FraFornecedor.Top = 0
    FraFornecedor.Visible = True
    '****************************************************************************************************************************
    Classif = "SicSocResTomTmp.Produto"
    '****************************************************************************************************************************
    Desativa_Botao
    Me.Show
    TxtCnpjCpf.SetFocus
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
   '****************************************************************************************************************************
    ReSizeFormMouseMove Me
   '****************************************************************************************************************************
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
   '****************************************************************************************************************************
    ReSizeFormMouseMove Me
   '****************************************************************************************************************************
End Sub
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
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
    TlbOpcoes.Buttons(6).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtSenha.Enabled = True
    '****************************************************************************************************************************
    FraTomadaPrincipal.Enabled = True
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtSenha.Enabled = False
    '****************************************************************************************************************************
    FraTomadaPrincipal.Enabled = False
    CmdOkEfetivar.Visible = False
End Sub
Private Sub Ler_Tabela()
    On Error GoTo 0
    TabelaCriada = ""
    CriarTabelaTmp
    DisplayTomada
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRegistro Then Exit Sub
    TabelaCriada = TxtRegistro
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* TOMADA ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE SicSocResTomTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO SicSocResTomTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSocResTom " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " AND Fornecedor =" + AspTip + TxtFornecedor + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO SicSocResTomTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + "Registro" + ", " + Chr(13)
    SQL = SQL + AspTip + TxtFornecedor + AspTip + ", " + Chr(13)
    SQL = SQL + "Produto" + ", " + Chr(13)
    SQL = SQL + " SUM(NVL(QtdTT,0)), " + Chr(13)
    SQL = SQL + " SUM(NVL(QtdTT,0)), " + Chr(13)
    SQL = SQL + "0, " + Chr(13)
    SQL = SQL + "0, " + Chr(13)
    SQL = SQL + "0, " + Chr(13)
    SQL = SQL + "0, " + Chr(13)
    SQL = SQL + "0, " + Chr(13)
    SQL = SQL + "0  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " SicSocResItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " AND NVL(QtdTT,0) >0 " + Chr(13)
    SQL = SQL + " AND Produto NOT IN (SELECT Produto FROM SicSocResTomTmp)"
    SQL = SQL + " GROUP BY Registro,Produto"
    AbreTabela.SqlSELECT (SQL)
    Screen.MousePointer = 0
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* TOMADA ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE FROM SicSocResTom WHERE Registro =" + MSqlStr(TxtRegistro)
    SQL = SQL + " AND Fornecedor =" + AspTip + TxtFornecedor + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO SicSocResTom "
    SQL = SQL + " SELECT * FROM SicSocResTomTmp WHERE Registro = " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND Fornecedor =" + AspTip + TxtFornecedor + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* TOMADA PADRAO ****************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT Fornecedor FROM SicSocCotForn WHERE Fornecedor =" + AspTip + TxtFornecedor + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = "INSERT INTO SicSocCotForn (Fornecedor,Data) " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + AspTip + TxtFornecedor + AspTip + ", " + Chr(13)
        SQL = SQL + MSqlDat(TblWorkEmp("Data")) + ")"
        AbreTabela.SqlSELECT (SQL)
    Else
        SQL = "UPDATE SicSocCotForn SET " + Chr(13)
        SQL = SQL + " Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " WHERE Fornecedor =" + AspTip + TxtFornecedor + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = "DELETE SicSocCotFornItem WHERE Fornecedor =" + AspTip + TxtFornecedor + AspTip
    SQL = SQL + " AND Produto IN (SELECT Produto FROM SicSocResTomTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO SicSocCotFornItem " + Chr(13)
    SQL = SQL + " SELECT Fornecedor" + ", " + Chr(13)
    SQL = SQL + " Produto" + ", " + Chr(13)
    SQL = SQL + " 1" + ", " + Chr(13)
    SQL = SQL + " QtdMin" + ", " + Chr(13)
    SQL = SQL + " Unitario" + ", " + Chr(13)
    SQL = SQL + " Frete" + ", " + Chr(13)
    SQL = SQL + " Encargos" + ", " + Chr(13)
    SQL = SQL + " Total" + ", " + Chr(13)
    SQL = SQL + " DifIcms" + "  " + Chr(13)
    SQL = SQL + " FROM SicSocResTomTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
    TxtRegistro = ""
    LblRegistroDescricao.Caption = ""
    '****************************************************************************************************************************
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    '****************************************************************************************************************************
    '********************************************* TOMADA ***********************************************************************
    '****************************************************************************************************************************
    ScrollTomada = 0
    For A = 0 To 9
        TxtGridTomada(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE SicSocResTomTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridSicSocResTom.Close
    On Error GoTo 0
    SQL = "SELECT 1 FROM DUAL"
    TblGridSicSocResTom.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridTomada.DataSource = TblGridSicSocResTom
    '****************************************************************************************************************************
End Sub
Private Sub Botao_Gravar()
    If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
    Gravar.Enabled = True
    Gravar.SetFocus
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRegistro.SetFocus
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
        OptRegistro.Visible = True
        OptEspecie.Visible = True
        Navega.Visible = True
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "SicSocResTomada.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Movimentação de Tomadas"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridSicSocResTomada.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me: FrmSicCotTomada.Show
    End If
    If Button.Key = "CmdReSize" Then
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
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
    Unload Me: FrmSicCotTomada.Show
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    CmdOK.Enabled = False
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me: FrmSicCotTomada.Show
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    TxtCnpjCpf.BackColor = &H80000005
    If TxtCnpjCpf = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtCnpjCpf) > 0 Then
        CnpjCpo = ""
        For A = 1 To Len(TxtCnpjCpf)
            If Mid(TxtCnpjCpf, A, 1) >= "0" And Mid(TxtCnpjCpf, A, 1) <= "9" Then
                CnpjCpo = CnpjCpo + Mid(TxtCnpjCpf, A, 1)
            End If
        Next A
        CnpjCpo = Right("0000000000000000" + CnpjCpo, 14)
        Cnpj = Mid(CnpjCpo, 1, 2) + "." + Mid(CnpjCpo, 3, 3) + "." + Mid(CnpjCpo, 6, 3) + "/" + Mid(CnpjCpo, 9, 4) + "-" + Mid(CnpjCpo, 13, 2)
        Cpf = Mid(CnpjCpo, 4, 3) + "." + Mid(CnpjCpo, 7, 3) + "." + Mid(CnpjCpo, 10, 3) + "-" + Mid(CnpjCpo, 13, 2)
        GetCgcCpf = CnpjCpo
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
    End If
    SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + Cnpj + AspTip + " OR  CnpjCpf LIKE " + AspTip + Cpf + "%" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Cnpj/Cpf do Emitente Não Cadastrado", vbExclamation, "Atenção  !!!"
        TxtCnpjCpf.SetFocus
        Set TblCons = Nothing
        Exit Sub
    End If
    TxtFornecedor = TblCons("Codigo")
    DescricaoFornecedor
    Set TblCons = Nothing
End Sub
Private Sub DescricaoFornecedor()
    If TxtFornecedor = "" Then Exit Sub
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + AspTip + TxtFornecedor + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        Set TblConsCep = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCep.EOF) Then
            TxtCnpjCpf = TblCons("CnpjCpf")
            SenhaFornecedor = MNull(TblCons("Senha"))
            LblFornecedorDescricao.Caption = TblCons("Razao") + "/" + TblCons("Nome") + "-" + TblConsCep("UF")
            LblForn.Caption = TblCons("Codigo") + " " + TblCons("CnpjCpf") + "/" + TblCons("Razao") + "-" + TblConsCep("UF")
            If MVal(TblCons("Cep")) = 0 Then
                MsgBox "Fornecedor com CEP Zerado!!!", vbCritical, "Atenção  !!!"
            End If
        End If
        Set TblConsCep = Nothing
        TxtSenha.SetFocus
    Else
        LblFornecedorDescricao.Caption = ""
        If TxtFornecedor <> "" Then
            MsgBox "Fornecedor Não Cadastrado", vbExclamation, "Atenção  !!!"
            TxtFornecedor.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtSenha_GotFocus()
    TxtSenha.SelStart = 0
    TxtSenha.SelLength = Len(TxtSenha)
    TxtSenha.BackColor = &H80000016
End Sub
Private Sub TxtSenha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSenha = ""
        FocoPoint = True
        Set Foco = Me.TxtSenha
        FrmGridCadSenha.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSenha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me: FrmSicCotTomada.Show
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSenha_Change()
    If TxtSenha = "" Then
       CmdOK.Enabled = False
    End If
End Sub
Private Sub TxtSenha_LostFocus()
    TxtSenha.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtSenha) <> 0 Then
        If TxtSenha <> SenhaFornecedor Then
            MsgBox "Senha Invalida !!!", vbCritical, "Atenção !!!"
            Unload Me: FrmSicCotTomada.Show
            Exit Sub
        End If
        CmdOK.Enabled = True
    End If
End Sub
Private Sub CmdCancel_Click()
    TxtFornecedor = ""
    Unload Me
End Sub
Private Sub CmdOk_Click()
    FraFornecedor.Visible = False
    Limpa_Campos
    Ativa_Botao
End Sub
Private Sub TxtRegistro_GotFocus()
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
        FrmGridSicSocResTomada.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtRegistro = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        DescricaoRegistro
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    '****************************************************************************************************************************
    If TxtRegistro <> "" Then
        MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    End If
    '****************************************************************************************************************************
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If TxtRegistro = "" Then Exit Sub
    SQL = "SELECT * FROM SicSocRes WHERE Registro = " + MSqlStr(TxtRegistro)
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub DescricaoRegistro()
    If TxtRegistro = "" Then TxtRegistro.SetFocus
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
    SQL = "SELECT * FROM SicSocRes WHERE Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Registro = TxtRegistro
        Descricao = "SOC:" + Format(TblCons("Data"), "DD/MM/YYYY") + "   Usuario :" + TblCons("Usuario")
    Else
        LblRegistroDescricao.Caption = ""
        MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
        TxtRegistro.SetFocus
        GoTo 100
    End If
    Set TblCons = Nothing
100
    Limpa_Campos
    TxtRegistro = Registro
    LblRegistroDescricao.Caption = Descricao
End Sub
Private Sub CmdOkEfetivar_Click()
    Botao_Gravar
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* TOMADA ***********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollTomada.Min = 0
    ScrollTomada.Value = 0
    ScrollTomada.Max = 0
    For A = 0 To 9
        TxtGridTomada(A).Alignment = DBGridTomada.Columns(A).Alignment
        TxtGridTomada(A).Top = 0
        TxtGridTomada(A).Left = PosL
        TxtGridTomada(A).Width = DBGridTomada.Columns(A).Width
        ScrollTomada.Max = ScrollTomada.Max + DBGridTomada.Columns(A).Width
        PosL = PosL + DBGridTomada.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraTomadaPrincipal.Caption = ""
    FraTomada.Caption = ""
    FraTomadaBase.Caption = ""
    FraTomadaNavega.Caption = ""
    FraTomadaDados.Caption = ""
    FraTomadaBase.BorderStyle = 0
    FraTomadaNavega.BorderStyle = 0
    FraTomadaDados.BorderStyle = 0
    FraTomadaBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridTomada.Left = 100
    DBGridTomada.Top = 50
    DBGridTomada.Height = 1420
    DBGridTomada.Width = PosL
    '****************************************************************************************************************************
    FraTomada.Left = 100
    FraTomada.Top = 150
    FraTomada.Height = 2800
    FraTomada.Width = 10300
    '****************************************************************************************************************************
    FraTomadaBase.Left = 700
    FraTomadaBase.Top = 120
    FraTomadaBase.Height = 2100
    FraTomadaBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraTomadaNavega.Left = 0
    FraTomadaNavega.Top = 0
    FraTomadaNavega.Height = 1500
    FraTomadaNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraTomadaDados.Left = 0
    FraTomadaDados.Top = 1500
    FraTomadaDados.Height = 500
    FraTomadaDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraTomadaBotao.Left = 1000
    FraTomadaBotao.Top = 2300
    FraTomadaBotao.Height = 400
    FraTomadaBotao.Width = 1300
    '****************************************************************************************************************************
    CmdTomadaFirst.Left = 100
    CmdTomadaFirst.Top = 500
    CmdTomadaFirst.Height = 300
    CmdTomadaFirst.Width = 300
    '****************************************************************************************************************************
    CmdTomadaPrevious.Left = 100
    CmdTomadaPrevious.Top = 800
    CmdTomadaPrevious.Height = 300
    CmdTomadaPrevious.Width = 300
    '****************************************************************************************************************************
    CmdTomadaNext.Left = 100
    CmdTomadaNext.Top = 1100
    CmdTomadaNext.Height = 300
    CmdTomadaNext.Width = 300
    '****************************************************************************************************************************
    CmdTomadaLast.Left = 100
    CmdTomadaLast.Top = 1400
    CmdTomadaLast.Height = 300
    CmdTomadaLast.Width = 300
    '****************************************************************************************************************************
End Sub
Private Sub ScrollTomada_Change()
    '****************************************************************************************************************************
    '********************************************* TOMADA ***********************************************************************
    '****************************************************************************************************************************
    FraTomadaNavega.Left = -ScrollTomada.Value
    FraTomadaDados.Left = -ScrollTomada.Value
End Sub
'*********************************************************************************************************************************
'************************************************** TOMADA ***********************************************************************
'*********************************************************************************************************************************
Private Sub CmdTomada_GotFocus(Index As Integer)
    ScrollTomada.Value = 0
    FraTomadaNavega.Left = 0
End Sub
Private Sub CmdTomada_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdTomada_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdTomada(Index).SetFocus
End Sub
Private Sub CmdTomada_Click(Index As Integer)
    DoEvents
    If ColunaSel = "" Then ColunaSel = "Produto"
    If Index = 3 Then
        Screen.MousePointer = vbHourglass
        SQL = "SELECT Produto " + Chr(13)
        SQL = SQL + " FROM SicSocResTomTmp " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TblCons.MoveFirst
           While Not (TblCons.EOF)
                SQL = "SELECT * FROM SicSocCotFornItem WHERE Fornecedor = " + AspTip + TxtFornecedor + AspTip + Chr(13)
                SQL = SQL + " AND Produto = " + AspTip + TblCons("Produto") + AspTip
                Set TblConsCot = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsCot.EOF) Then
                        SQL = "UPDATE SicSocResTomTmp SET " + Chr(13)
                        SQL = SQL + " QtdMin = " + MSqlNum(TblConsCot("QtdMin")) + ", " + Chr(13)
                        SQL = SQL + " Unitario = " + MSqlNum(TblConsCot("Unitario")) + ", " + Chr(13)
                        SQL = SQL + " Frete = " + MSqlNum(TblConsCot("Frete")) + ", " + Chr(13)
                        SQL = SQL + " Encargos = " + MSqlNum(TblConsCot("Encargos")) + ", " + Chr(13)
                        SQL = SQL + " Total = " + MSqlNum(TblConsCot("Total")) + ", " + Chr(13)
                        SQL = SQL + " DifIcms = " + MSqlNum(TblConsCot("DifIcms")) + "  " + Chr(13)
                        SQL = SQL + " WHERE Produto = " + AspTip + TblCons("Produto") + AspTip
                        AbreTabela.SqlSELECT (SQL)
                End If
                TblCons.MoveNext
           Wend
        End If
        Set TblCons = Nothing
        DisplayTomada
        '************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************
        GoTo 1000
        Exit Sub
    End If
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Produto AS " + DBGridTomada.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.NomeComplementar AS " + DBGridTomada.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Qtd AS " + DBGridTomada.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " 'UN' AS " + DBGridTomada.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.QtdMin AS " + DBGridTomada.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Unitario AS " + DBGridTomada.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Frete AS " + DBGridTomada.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Encargos AS " + DBGridTomada.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Total AS " + DBGridTomada.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.DifIcms AS " + DBGridTomada.Columns(9).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocResTomTmp ," + Chr(13)
        SQL = SQL + " CadProduto " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Produto = CadProduto.Codigo " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",SicSocResTomTmp.Produto"
            Classif = ColClass
        Else
            SQL = SQL + " ORDER BY " + Classif
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridSicSocResTom.Close
        On Error GoTo 0
        TblGridSicSocResTom.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridTomada.DataSource = TblGridSicSocResTom
        If Not (TblGridSicSocResTom.EOF) Then TblGridSicSocResTom.MoveLast
        CmdTomadaScroll.Value = CmdTomadaScroll.Max
        GoTo 1000
        Exit Sub
    End If
    If TxtGridTomada(0) = "" Then
        TxtGridTomada(0).SetFocus
        Exit Sub
    End If
    '************************************************************************************************************************
    If TxtGridTomada(0) = "" Then TxtGridTomada(0).SetFocus: Exit Sub
    If TxtGridTomada(1) = "" Then TxtGridTomada(1).SetFocus: Exit Sub
    If TxtGridTomada(2) = "" Then TxtGridTomada(2) = "0"
    If TxtGridTomada(3) = "" Then TxtGridTomada(3).SetFocus: Exit Sub
    If TxtGridTomada(4) = "" Then TxtGridTomada(4).SetFocus: Exit Sub
    If TxtGridTomada(5) = "" Then TxtGridTomada(5).SetFocus: Exit Sub
    If TxtGridTomada(6) = "" Then TxtGridTomada(6) = "0"
    If TxtGridTomada(7) = "" Then TxtGridTomada(7) = "0"
    If TxtGridTomada(8) = "" Then TxtGridTomada(8) = "0"
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE SicSocResTomTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Produto = " + AspTip + TxtGridTomada(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO SicSocResTomTmp (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Fornecedor" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Qtd" + ", " + Chr(13)
        SQL = SQL + "QtdMin" + ", " + Chr(13)
        SQL = SQL + "Unitario" + ", " + Chr(13)
        SQL = SQL + "Frete" + ", " + Chr(13)
        SQL = SQL + "Encargos" + ", " + Chr(13)
        SQL = SQL + "Total" + ", " + Chr(13)
        SQL = SQL + "DifIcms" + ", " + Chr(13)
        SQL = SQL + "Ordem" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtFornecedor + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridTomada(0) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridTomada(2)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridTomada(4)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridTomada(5)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridTomada(6)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridTomada(7)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridTomada(8)) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridTomada(9)) + AspTip + ", " + Chr(13)
        SQL = SQL + MSqlStr("0") + ") "
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Produto AS " + DBGridTomada.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadProduto.NomeComplementar AS " + DBGridTomada.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Qtd AS " + DBGridTomada.Columns(2).DataField + " , " + Chr(13)
        SQL = SQL + " 'UN' AS " + DBGridTomada.Columns(3).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.QtdMin AS " + DBGridTomada.Columns(4).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Unitario AS " + DBGridTomada.Columns(5).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Frete AS " + DBGridTomada.Columns(6).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Encargos AS " + DBGridTomada.Columns(7).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Total AS " + DBGridTomada.Columns(8).DataField + " , " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.DifIcms AS " + DBGridTomada.Columns(9).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " SicSocResTomTmp ," + Chr(13)
        SQL = SQL + " CadProduto " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " SicSocResTomTmp.Produto = CadProduto.Codigo " + Chr(13)
        SQL = SQL + " ORDER BY " + Classif
        '****************************************************************************************************************************
        DBGridTomada.Visible = False
        DoEvents
        On Error Resume Next
        TblGridSicSocResTom.Close
        On Error GoTo 0
        TblGridSicSocResTom.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridTomada.DataSource = TblGridSicSocResTom
        '****************************************************************************************************************************
        TblGridSicSocResTom.MoveFirst
        '****************************************************************************************************************************
        On Error Resume Next
        If UltimoLoop = "" Then UltimoLoop = TxtGridTomada(0)
        For A = 1 To CmdTomadaScroll.Max
           If TblGridSicSocResTom("Produto") = UltimoLoop Then
              Exit For
           End If
           TblGridSicSocResTom.MoveNext
        Next A
        If Not (TblGridSicSocResTom.EOF) Then
            TblGridSicSocResTom.MoveNext
        End If
        UltimoLoop = TblGridSicSocResTom("Produto")
        PosAnt = A
        CmdTomadaScroll.Value = DBGridTomada.Row
        For A = 0 To 9
            TxtGridTomada(A) = DBGridTomada.Columns(A)
        Next A
        DBGridTomada.Visible = True
        DoEvents
        TxtGridTomada(0).SetFocus
        Exit Sub
    End If
1000
    '****************************************************************************************************************************
    DoEvents
    For A = 0 To 9
        TxtGridTomada(A) = ""
    Next A
    TxtGridTomada(0).SetFocus
End Sub
Private Sub DisplayTomada()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.Produto AS " + DBGridTomada.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadProduto.NomeComplementar AS " + DBGridTomada.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.Qtd AS " + DBGridTomada.Columns(2).DataField + " , " + Chr(13)
    SQL = SQL + " 'UN' AS " + DBGridTomada.Columns(3).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.QtdMin AS " + DBGridTomada.Columns(4).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.Unitario AS " + DBGridTomada.Columns(5).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.Frete AS " + DBGridTomada.Columns(6).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.Encargos AS " + DBGridTomada.Columns(7).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.Total AS " + DBGridTomada.Columns(8).DataField + " , " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.DifIcms AS " + DBGridTomada.Columns(9).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " SicSocResTomTmp ," + Chr(13)
    SQL = SQL + " CadProduto " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " SicSocResTomTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY " + Classif
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridSicSocResTom.Close
    DBGridTomada.Visible = False
    DoEvents
    TblGridSicSocResTom.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridTomada.DataSource = TblGridSicSocResTom
    If Not (TblGridSicSocResTom.EOF) Then TblGridSicSocResTom.MoveLast
    CmdTomadaScroll.Max = PSqlCount(SQL)
    CmdTomadaScroll.Value = CmdTomadaScroll.Max
    DBGridTomada.Visible = True
    DoEvents
    
End Sub
Private Sub CmdTomadaFirst_Click()
    If Not (TblGridSicSocResTom.EOF) Then TblGridSicSocResTom.MoveFirst
    CmdTomadaFirst.SetFocus
    CmdTomadaScroll.Value = CmdTomadaScroll.Min
    PosAnt = CmdTomadaScroll.Value
    For A = 0 To 9: TxtGridTomada(A) = "": Next A
    DoEvents
    UltimoLoop = DBGridTomada.Columns(0)
End Sub
Private Sub CmdTomadaPrevious_Click()
    On Error Resume Next
    If Not TblGridSicSocResTom.BOF Then TblGridSicSocResTom.MovePrevious
    If DBGridTomada.Row < 0 Then TblGridSicSocResTom.MoveFirst
    CmdTomadaPrevious.SetFocus
    CmdTomadaScroll.Value = CmdTomadaScroll.Value - 1
    PosAnt = CmdTomadaScroll.Value
    For A = 0 To 9: TxtGridTomada(A) = "": Next A
    DoEvents
    UltimoLoop = DBGridTomada.Columns(0)
End Sub
Private Sub CmdTomadaNext_Click()
    If Not TblGridSicSocResTom.EOF Then TblGridSicSocResTom.MoveNext
    If DBGridTomada.Row < 0 Then TblGridSicSocResTom.MoveLast
    CmdTomadaNext.SetFocus
    CmdTomadaScroll.Value = CmdTomadaScroll.Value + 1
    PosAnt = CmdTomadaScroll.Value
    For A = 0 To 9: TxtGridTomada(A) = "": Next A
    DoEvents
    UltimoLoop = DBGridTomada.Columns(0)
End Sub
Private Sub CmdTomadaLast_Click()
    If Not (TblGridSicSocResTom.EOF) Then TblGridSicSocResTom.MoveLast
    CmdTomadaLast.SetFocus
    CmdTomadaScroll.Value = CmdTomadaScroll.Max
    PosAnt = CmdTomadaScroll.Value
    For A = 0 To 9: TxtGridTomada(A) = "": Next
    DoEvents
    UltimoLoop = DBGridTomada.Columns(0)
End Sub
Private Sub CmdTomadaScroll_Click()
    On Error Resume Next
    If Not (TblGridSicSocResTom.EOF) Then TblGridSicSocResTom.MoveFirst
    DBGridTomada.Visible = False
    DoEvents
    For A = 1 To CmdTomadaScroll.Value - 1
        If Not TblGridSicSocResTom.EOF Then TblGridSicSocResTom.MoveNext
    Next A
    If DBGridTomada.Row < 0 Then TblGridSicSocResTom.MoveLast
    DBGridTomada.Visible = True
    DoEvents
    CmdTomadaDisp
    PosAnt = CmdTomadaScroll.Value
    For A = 0 To 9: TxtGridTomada(A) = "": Next A
    DoEvents
    UltimoLoop = DBGridTomada.Columns(0)
End Sub
Private Sub CmdTomadaDisp()
    On Error Resume Next
    ColunaTomadaSel = DBGridTomada.Columns(DBGridTomada.SelStartCol).DataField
    CmdTomada(2).ToolTipText = "Classificar por " + ColunaTomadaSel
    On Error Resume Next
    For A = 0 To 19
        TxtGridTomada(A) = DBGridTomada.Columns(A)
    Next A
End Sub
Private Sub DBGridTomada_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaSel = DBGridTomada.Columns(DBGridTomada.SelStartCol).DataField
    CmdTomada(2).ToolTipText = "Classificar por " + ColunaSel
    For A = 0 To 9
        TxtGridTomada(A) = DBGridTomada.Columns(A)
    Next A
    TxtGridTomada(0).SetFocus
    UltimoLoop = DBGridTomada.Columns(0)
End Sub
Private Sub TxtGridTomada_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '****************************************************************************************************************************
    DoEvents
    TxtGridTomada(Index).SelStart = 0
    TxtGridTomada(Index).SelLength = Len(TxtGridTomada(Index))
    TxtGridTomada(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridTomada(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000 * (Me.Width / 11595)
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollTomada.Value = ScrollPosicao
    FraTomadaNavega.Left = -ScrollTomada.Value
End Sub
Private Sub TxtGridTomada_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridTomada(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridTomada(Index)
            FrmGridCadProduto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridTomada_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridTomada(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 0 Then TxtGridTomada(4).SetFocus: Exit Sub
        If Index = 7 Then TxtGridTomada(9).SetFocus: Exit Sub
        If Index = 9 Then
            CmdTomada(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridTomada_LostFocus(Index As Integer)
    Dim Masc(9) As String
    Masc(0) = "#####-#"                 'Produto
    Masc(1) = ""                        'Nome
    Masc(2) = "9999999#,#"              'Qtd
    Masc(3) = ""                        'Conversorunidade
    Masc(4) = "9999999#,#"              'QtdMin
    Masc(5) = "9999999#,####"           'Unitario
    Masc(6) = "99#,#"                   'Frete
    Masc(7) = "99999#,####"             'Encargos
    Masc(8) = "999999999#,##"           'Total
    Masc(9) = "9#,##"                   'DifIcms
    TxtGridTomada(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridTomada(0) = "" And FocoPoint = False Then
        For A = 0 To 9
            TxtGridTomada(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridTomada(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridTomada(Index): Mascara: TxtGridTomada(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.Produto AS " + DBGridTomada.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadProduto.NomeComplementar AS " + DBGridTomada.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.Qtd AS " + DBGridTomada.Columns(2).DataField + " , " + Chr(13)
            SQL = SQL + " 'UN' AS " + DBGridTomada.Columns(3).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.QtdMin AS " + DBGridTomada.Columns(4).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.Unitario AS " + DBGridTomada.Columns(5).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.Frete AS " + DBGridTomada.Columns(6).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.Encargos AS " + DBGridTomada.Columns(7).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.Total AS " + DBGridTomada.Columns(8).DataField + " , " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.DifIcms AS " + DBGridTomada.Columns(9).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " SicSocResTomTmp" + " ," + Chr(13)
            SQL = SQL + " CadProduto" + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " SicSocResTomTmp.Produto = CadProduto.Codigo " + Chr(13)
            SQL = SQL + " AND  SicSocResTomTmp.Produto = " + AspTip + TxtGridTomada(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 9
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridTomada(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridTomada(A): Mascara: TxtGridTomada(A) = MascRet
                        End If
                    Else
                        TxtGridTomada(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
                SQL = "SELECT * FROM CadProduto " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + AspTip + TxtGridTomada(Index) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
                    TxtGridTomada(Index).SetFocus
                    Set TblCons = Nothing
                    Exit Sub
                Else
                    TxtGridTomada(Index + 1) = TblCons("NomeComplementar")
                    TxtGridTomada(Index + 3) = "UN"
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 5 Or Index = 6 Or Index = 7 Then
            Total = MVal(TxtGridTomada(5)) * (1 + MVal(TxtGridTomada(6)) / 100) + MVal(TxtGridTomada(7))
            MascMsg = "": MascTip = Masc(8): MascCpo = Total: Mascara:  TxtGridTomada(8) = MascRet
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    ControlFormOk = False
    '****************************************************************************************************************************
    ServerOk = ""
End Sub
