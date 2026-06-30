VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivCadEmpresa 
   Caption         =   "Cadastro de Empresas - Dados Auxiliares "
   ClientHeight    =   6375
   ClientLeft      =   1965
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
   Icon            =   "FrmLivCadEmpresa.frx":0000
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
      TabIndex        =   98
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
            Object.Visible         =   0   'False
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
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Frame Frame1 
      Height          =   5985
      Left            =   0
      TabIndex        =   0
      Top             =   420
      Width           =   11445
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   230
         TabIndex        =   89
         Top             =   5070
         Width           =   10335
         _Version        =   65536
         _ExtentX        =   18230
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   90
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCadEmpresa.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   91
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCadEmpresa.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   92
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
         TabIndex        =   93
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCadEmpresa.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   94
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCadEmpresa.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   95
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivCadEmpresa.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Código"
         Height          =   195
         Left            =   5535
         TabIndex        =   96
         Top             =   5220
         Width           =   855
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   6720
         TabIndex        =   97
         Top             =   5220
         Width           =   735
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10860
         Top             =   5520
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
         Left            =   120
         Top             =   5460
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
               Picture         =   "FrmLivCadEmpresa.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":46FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCadEmpresa.frx":4A18
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10620
         TabIndex        =   99
         ToolTipText     =   "EFETIVAR"
         Top             =   5040
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivCadEmpresa.frx":4D34
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4550
         Left            =   240
         TabIndex        =   1
         Top             =   195
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   8017
         _Version        =   393216
         Tabs            =   7
         TabsPerRow      =   7
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmLivCadEmpresa.frx":560E
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "SSFrame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Dados"
         TabPicture(1)   =   "FrmLivCadEmpresa.frx":562A
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "SSFrame2"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Inscr.Est.S.Trib."
         TabPicture(2)   =   "FrmLivCadEmpresa.frx":5646
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraIESTPrinc"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Regime Trib."
         TabPicture(3)   =   "FrmLivCadEmpresa.frx":5662
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "SSFrame4"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Observações"
         TabPicture(4)   =   "FrmLivCadEmpresa.frx":567E
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "SSFrame3"
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "Sped"
         TabPicture(5)   =   "FrmLivCadEmpresa.frx":569A
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "SSFrame5"
         Tab(5).Control(0).Enabled=   0   'False
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "Aliquotas"
         TabPicture(6)   =   "FrmLivCadEmpresa.frx":56B6
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "FraAliqPrincipal"
         Tab(6).ControlCount=   1
         Begin Threed.SSFrame FraAliqPrincipal 
            Height          =   4100
            Left            =   -74880
            TabIndex        =   183
            Top             =   350
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   7232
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
            Begin VB.Frame FraAliquotaPrincipal 
               Caption         =   "FraAliquotaPrincipal"
               Height          =   3105
               Left            =   100
               TabIndex        =   184
               Top             =   400
               Width           =   10500
               Begin VB.Frame FraAliquota 
                  Caption         =   "FraAliquota"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   185
                  Top             =   150
                  Width           =   10300
                  Begin VB.CommandButton CmdAliquotaLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":56D2
                     Style           =   1  'Graphical
                     TabIndex        =   200
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdAliquotaNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":5F9C
                     Style           =   1  'Graphical
                     TabIndex        =   199
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdAliquotaPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":6866
                     Style           =   1  'Graphical
                     TabIndex        =   198
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdAliquotaFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":7130
                     Style           =   1  'Graphical
                     TabIndex        =   197
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.Frame FraAliquotaBase 
                     Caption         =   "FraAliquotaBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   191
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraAliquotaDados 
                        Caption         =   "                                                                                           FraAliquotaDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   194
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridAliquota 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   195
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridAliquota 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   196
                           Top             =   0
                           Width           =   280
                        End
                     End
                     Begin VB.Frame FraAliquotaNavega 
                        Caption         =   "FraAliquotaNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   192
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridAliquota 
                           Bindings        =   "FrmLivCadEmpresa.frx":79FA
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   193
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
                              DataField       =   "Mesano"
                              Caption         =   "MesAno"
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
                              DataField       =   "Aliquota"
                              Caption         =   "Aliquota"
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
                                 ColumnWidth     =   705,26
                              EndProperty
                              BeginProperty Column01 
                                 Alignment       =   1
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   705,26
                              EndProperty
                           EndProperty
                        End
                     End
                  End
                  Begin VB.Frame FraAliquotaBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   186
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdAliquota 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   187
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmLivCadEmpresa.frx":7A12
                     End
                     Begin Threed.SSCommand CmdAliquota 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   188
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmLivCadEmpresa.frx":7D2C
                     End
                     Begin Threed.SSCommand CmdAliquota 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   189
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmLivCadEmpresa.frx":7E86
                     End
                  End
                  Begin VB.HScrollBar ScrollAliquota 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   190
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin MSComctlLib.Slider CmdAliquotaScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   201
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
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   4100
            Left            =   120
            TabIndex        =   2
            Top             =   350
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   7232
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.23
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.TextBox TxtEmail 
               Height          =   285
               Left            =   1740
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   22
               Top             =   2600
               Width           =   5895
            End
            Begin VB.TextBox TxtIE 
               Height          =   285
               Left            =   1740
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   20
               Top             =   2300
               Width           =   2183
            End
            Begin VB.TextBox TxtCnpj 
               Height          =   285
               Left            =   1740
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   18
               Top             =   2000
               Width           =   2183
            End
            Begin VB.TextBox TxtFantasia 
               Height          =   285
               Left            =   1740
               Locked          =   -1  'True
               MaxLength       =   15
               TabIndex        =   14
               Top             =   1700
               Width           =   2000
            End
            Begin VB.TextBox TxtNome 
               Height          =   285
               Left            =   1740
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   6
               Top             =   800
               Width           =   4735
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1740
               MaxLength       =   2
               TabIndex        =   4
               Top             =   500
               Width           =   400
            End
            Begin VB.TextBox TxtCep 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1740
               Locked          =   -1  'True
               MaxLength       =   8
               TabIndex        =   8
               Top             =   1100
               Width           =   1023
            End
            Begin VB.TextBox TxtEndereco 
               Height          =   285
               Left            =   1740
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   11
               Top             =   1400
               Width           =   5895
            End
            Begin VB.TextBox TxtNumero 
               Height          =   285
               Left            =   7635
               Locked          =   -1  'True
               MaxLength       =   6
               TabIndex        =   12
               Top             =   1400
               Width           =   1020
            End
            Begin VB.TextBox TxtFone 
               Height          =   285
               Left            =   6660
               Locked          =   -1  'True
               MaxLength       =   15
               TabIndex        =   16
               Top             =   1700
               Width           =   2000
            End
            Begin VB.Label LblEmail 
               AutoSize        =   -1  'True
               Caption         =   "E&mail :"
               Height          =   195
               Left            =   570
               TabIndex        =   21
               Top             =   2600
               Width           =   465
            End
            Begin VB.Label LblIE 
               AutoSize        =   -1  'True
               Caption         =   "IE :"
               Height          =   195
               Left            =   570
               TabIndex        =   19
               Top             =   2300
               Width           =   240
            End
            Begin VB.Label LblCnpj 
               AutoSize        =   -1  'True
               Caption         =   "Cnp&j :"
               Height          =   195
               Left            =   570
               TabIndex        =   17
               Top             =   2000
               Width           =   405
            End
            Begin VB.Label LblFantasia 
               AutoSize        =   -1  'True
               Caption         =   "&Fantasia :"
               Height          =   195
               Left            =   570
               TabIndex        =   13
               Top             =   1700
               Width           =   690
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   195
               Left            =   570
               TabIndex        =   5
               Top             =   800
               Width           =   510
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "C&odigo :"
               Height          =   195
               Left            =   570
               TabIndex        =   3
               Top             =   500
               Width           =   585
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Ce&p :"
               Height          =   195
               Left            =   570
               TabIndex        =   7
               Top             =   1100
               Width           =   375
            End
            Begin VB.Label LblCepDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2745
               TabIndex        =   9
               Top             =   1100
               Width           =   5895
            End
            Begin VB.Label LblEndereço 
               AutoSize        =   -1  'True
               Caption         =   "En&dereço :"
               Height          =   195
               Left            =   570
               TabIndex        =   10
               Top             =   1400
               Width           =   780
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Telefone : "
               Height          =   195
               Left            =   5490
               TabIndex        =   15
               Top             =   1700
               Width           =   765
            End
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   4100
            Left            =   -74880
            TabIndex        =   23
            Top             =   350
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   7232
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
            Begin VB.TextBox TxtAliquotaPadrao 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2200
               TabIndex        =   28
               ToolTipText     =   "Para Super Simples Nacional informe a Aliquota "
               Top             =   800
               Width           =   780
            End
            Begin VB.TextBox TxtContato 
               Height          =   285
               Left            =   2200
               MaxLength       =   28
               TabIndex        =   31
               Top             =   1100
               Width           =   4735
            End
            Begin VB.TextBox TxtTipo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2200
               MaxLength       =   1
               TabIndex        =   25
               Top             =   500
               Width           =   360
            End
            Begin VB.Label LblRegime 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   36
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C000C0&
               Height          =   825
               Left            =   5115
               TabIndex        =   182
               Top             =   1980
               Width           =   225
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "%"
               Height          =   210
               Left            =   3180
               TabIndex        =   29
               Top             =   810
               Width           =   150
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "Aliquota Padrão ICMS :"
               Height          =   210
               Left            =   495
               TabIndex        =   27
               Top             =   795
               Width           =   1635
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               Caption         =   "&Contato:"
               Height          =   210
               Left            =   495
               TabIndex        =   30
               Top             =   1095
               Width           =   600
            End
            Begin VB.Label Label3 
               Alignment       =   2  'Center
               Caption         =   "(I)ndústria   (C)omércio   (S)erviço    (M)icro Empresa/EPP/Super Simples  Para Simples Federal use ( I / C / S )"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   420
               Left            =   2610
               TabIndex        =   26
               Top             =   360
               Width           =   6225
            End
            Begin VB.Label LblCodMunic 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo  :"
               Height          =   210
               Left            =   495
               TabIndex        =   24
               Top             =   495
               Width           =   435
            End
         End
         Begin Threed.SSFrame FraIESTPrinc 
            Height          =   4100
            Left            =   -74880
            TabIndex        =   32
            Top             =   350
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   7232
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.Frame FraIESTPrincipal 
               Caption         =   "FraIESTPrincipal"
               Height          =   3105
               Left            =   0
               TabIndex        =   33
               Top             =   400
               Width           =   10500
               Begin VB.Frame FraIEST 
                  Caption         =   "FraIEST"
                  Height          =   2800
                  Left            =   100
                  TabIndex        =   34
                  Top             =   150
                  Width           =   10300
                  Begin VB.HScrollBar ScrollIEST 
                     Height          =   255
                     LargeChange     =   1100
                     Left            =   2700
                     Max             =   6010
                     SmallChange     =   600
                     TabIndex        =   39
                     Top             =   2340
                     Width           =   7400
                  End
                  Begin VB.Frame FraIESTBotao 
                     Height          =   400
                     Left            =   1000
                     TabIndex        =   35
                     Top             =   2300
                     Width           =   1300
                     Begin Threed.SSCommand CmdIEST 
                        Height          =   300
                        Index           =   0
                        Left            =   0
                        TabIndex        =   36
                        ToolTipText     =   "Incluir/Alterar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmLivCadEmpresa.frx":8420
                     End
                     Begin Threed.SSCommand CmdIEST 
                        Height          =   300
                        Index           =   1
                        Left            =   300
                        TabIndex        =   37
                        ToolTipText     =   "Excluir"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmLivCadEmpresa.frx":873A
                     End
                     Begin Threed.SSCommand CmdIEST 
                        Height          =   300
                        Index           =   2
                        Left            =   600
                        TabIndex        =   38
                        ToolTipText     =   "Classificar"
                        Top             =   0
                        Width           =   300
                        _Version        =   65536
                        _ExtentX        =   529
                        _ExtentY        =   529
                        _StockProps     =   78
                        BevelWidth      =   0
                        Picture         =   "FrmLivCadEmpresa.frx":8894
                     End
                  End
                  Begin VB.Frame FraIESTBase 
                     Caption         =   "FraIESTBase"
                     Height          =   2100
                     Left            =   680
                     TabIndex        =   40
                     Top             =   120
                     Width           =   9500
                     Begin VB.Frame FraIESTNavega 
                        Caption         =   "FraIESTNavega"
                        Height          =   1250
                        Left            =   150
                        TabIndex        =   41
                        Top             =   150
                        Width           =   13300
                        Begin MSDataGridLib.DataGrid DBGridIEST 
                           Bindings        =   "FrmLivCadEmpresa.frx":8E2E
                           Height          =   1420
                           Left            =   100
                           TabIndex        =   42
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
                              DataField       =   "UF"
                              Caption         =   "UF"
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
                              DataField       =   "IE"
                              Caption         =   "Incr.Est.-ST"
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
                                 ColumnWidth     =   345,26
                              EndProperty
                              BeginProperty Column01 
                                 ColumnAllowSizing=   0   'False
                                 ColumnWidth     =   1800
                              EndProperty
                           EndProperty
                        End
                     End
                     Begin VB.Frame FraIESTDados 
                        Caption         =   "                                                                                           FraIESTDados"
                        Height          =   500
                        Left            =   200
                        TabIndex        =   43
                        Top             =   1500
                        Width           =   13300
                        Begin VB.TextBox TxtGridIEST 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   1
                           Left            =   645
                           TabIndex        =   45
                           Top             =   0
                           Width           =   280
                        End
                        Begin VB.TextBox TxtGridIEST 
                           BackColor       =   &H80000018&
                           Height          =   285
                           Index           =   0
                           Left            =   360
                           TabIndex        =   44
                           Top             =   0
                           Width           =   280
                        End
                     End
                  End
                  Begin VB.CommandButton CmdIESTFirst 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":8E46
                     Style           =   1  'Graphical
                     TabIndex        =   46
                     Top             =   500
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIESTPrevious 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":9710
                     Style           =   1  'Graphical
                     TabIndex        =   47
                     Top             =   800
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIESTNext 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":9FDA
                     Style           =   1  'Graphical
                     TabIndex        =   48
                     Top             =   1100
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin VB.CommandButton CmdIESTLast 
                     Height          =   300
                     Left            =   100
                     Picture         =   "FrmLivCadEmpresa.frx":A8A4
                     Style           =   1  'Graphical
                     TabIndex        =   49
                     Top             =   1400
                     UseMaskColor    =   -1  'True
                     Width           =   300
                  End
                  Begin MSComctlLib.Slider CmdIESTScroll 
                     Height          =   1335
                     Left            =   450
                     TabIndex        =   50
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
         End
         Begin Threed.SSFrame SSFrame3 
            Height          =   4100
            Left            =   -74880
            TabIndex        =   51
            Top             =   350
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   7232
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
            Begin VB.TextBox TxtObservacao 
               Height          =   1155
               Left            =   1530
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   53
               Top             =   1560
               Width           =   8000
            End
            Begin VB.Label LblObservação 
               AutoSize        =   -1  'True
               Caption         =   "&Observação :"
               Height          =   195
               Left            =   360
               TabIndex        =   52
               Top             =   1560
               Width           =   960
            End
         End
         Begin Threed.SSFrame SSFrame5 
            Height          =   4100
            Left            =   -74880
            TabIndex        =   54
            Top             =   350
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   7232
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.23
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.Frame Frame5 
               Caption         =   "S-1250 (E-Social)"
               ForeColor       =   &H000000FF&
               Height          =   570
               Left            =   150
               TabIndex        =   80
               Top             =   2500
               Width           =   2350
               Begin VB.TextBox TxtEmpCertificado 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1900
                  MaxLength       =   2
                  TabIndex        =   82
                  Top             =   210
                  Width           =   360
               End
               Begin VB.Label LblEmpCertificado 
                  AutoSize        =   -1  'True
                  Caption         =   "&Empresa Certificado  :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   81
                  Top             =   210
                  Width           =   1590
               End
            End
            Begin VB.Frame Frame4 
               Caption         =   "Sped Contribuições"
               ForeColor       =   &H000000FF&
               Height          =   3390
               Left            =   7180
               TabIndex        =   203
               Top             =   150
               Width           =   3400
               Begin VB.CheckBox ChkCfop556 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Apr.Cr.Cfop ?556"
                  ForeColor       =   &H00008080&
                  Height          =   210
                  Left            =   1600
                  TabIndex        =   207
                  ToolTipText     =   "Apropriação do crédito para Cfop ?556 - Válido para todas as empresas"
                  Top             =   2760
                  Width           =   1700
               End
               Begin VB.CheckBox ChkFiscalC185 
                  Alignment       =   1  'Right Justify
                  Caption         =   "RS-C185-Fiscal"
                  ForeColor       =   &H00008080&
                  Height          =   210
                  Left            =   60
                  TabIndex        =   172
                  ToolTipText     =   "Válido para todas as empresas"
                  Top             =   2780
                  Width           =   1500
               End
               Begin VB.TextBox TxtPisCofinsCalculo 
                  Alignment       =   2  'Center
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
                  Left            =   1350
                  MaxLength       =   1
                  TabIndex        =   174
                  ToolTipText     =   "0-Padrão  1-Diferenciado"
                  Top             =   3000
                  Width           =   270
               End
               Begin VB.CheckBox ChkReduzIcmsM210 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Reduz Icms M210"
                  ForeColor       =   &H00FF0000&
                  Height          =   210
                  Left            =   1600
                  TabIndex        =   171
                  ToolTipText     =   "Válido para todas as empresas"
                  Top             =   2530
                  Width           =   1700
               End
               Begin VB.CheckBox ChkTributadoC111 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Tributados-C111"
                  ForeColor       =   &H000000C0&
                  Height          =   210
                  Left            =   60
                  TabIndex        =   170
                  ToolTipText     =   "Válido para todas as empresas"
                  Top             =   2530
                  Width           =   1500
               End
               Begin VB.TextBox TxtR1050_Conta 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   840
                  MaxLength       =   20
                  TabIndex        =   168
                  Top             =   1900
                  Width           =   2450
               End
               Begin VB.TextBox TxtR1050_Info_Compl 
                  Height          =   450
                  Left            =   1100
                  MaxLength       =   128
                  MultiLine       =   -1  'True
                  ScrollBars      =   2  'Vertical
                  TabIndex        =   166
                  ToolTipText     =   "Informação complementar do registro M215"
                  Top             =   1450
                  Width           =   2200
               End
               Begin VB.TextBox TxtR1050_Descr_Aj_Bc 
                  Height          =   450
                  Left            =   1100
                  MaxLength       =   64
                  MultiLine       =   -1  'True
                  ScrollBars      =   2  'Vertical
                  TabIndex        =   164
                  ToolTipText     =   "Descrição resumida do ajuste na base de cálculo."
                  Top             =   1000
                  Width           =   2200
               End
               Begin VB.TextBox TxtR1050_Processo 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1100
                  MaxLength       =   20
                  TabIndex        =   162
                  ToolTipText     =   " Número do processo, documento ou ato concessório ao qual o ajuste está vinculado, se houver."
                  Top             =   700
                  Width           =   2200
               End
               Begin VB.TextBox TxtR1050 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   2500
                  MaxLength       =   2
                  TabIndex        =   160
                  ToolTipText     =   "4.3.18 – Tabela Código de Ajustes de Base de Cálculo das Contribuições"
                  Top             =   400
                  Width           =   360
               End
               Begin VB.CheckBox ChkApenasTributado 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Apenas Tributados"
                  Height          =   210
                  Left            =   60
                  TabIndex        =   158
                  ToolTipText     =   "Válido para todas as empresas"
                  Top             =   200
                  Width           =   2750
               End
               Begin Threed.SSCommand CmdR1050 
                  Height          =   300
                  Left            =   3000
                  TabIndex        =   202
                  ToolTipText     =   "4.3.18 – Tabela Código de Ajustes de Base de Cálculo das Contribuições"
                  Top             =   400
                  Width           =   250
                  _Version        =   65536
                  _ExtentX        =   441
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmLivCadEmpresa.frx":B16E
               End
               Begin VB.Label LblPisCofinsCalculo 
                  AutoSize        =   -1  'True
                  Caption         =   "Forma de Calculo"
                  ForeColor       =   &H00008000&
                  Height          =   210
                  Left            =   60
                  TabIndex        =   173
                  Top             =   3000
                  Width           =   1245
               End
               Begin VB.Label LblR1050_Conta 
                  AutoSize        =   -1  'True
                  Caption         =   "&Conta :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   167
                  ToolTipText     =   "Informação complementar do registro M215"
                  Top             =   1900
                  Width           =   510
               End
               Begin VB.Label LblR1050_ContaDescricao 
                  Alignment       =   2  'Center
                  BackColor       =   &H80000005&
                  BorderStyle     =   1  'Fixed Single
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   6
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   375
                  Left            =   120
                  TabIndex        =   169
                  Top             =   2190
                  Width           =   3165
               End
               Begin VB.Label LblR1050_Info_Compl 
                  AutoSize        =   -1  'True
                  Caption         =   "&Info_Compl :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   165
                  ToolTipText     =   "Informação complementar do registro M215"
                  Top             =   1450
                  Width           =   885
               End
               Begin VB.Label LblR1050_Descr_Aj_Bc 
                  AutoSize        =   -1  'True
                  Caption         =   "&Descrição :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   163
                  ToolTipText     =   "Descrição resumida do ajuste na base de cálculo."
                  Top             =   1000
                  Width           =   825
               End
               Begin VB.Label LblR1050_Processo 
                  AutoSize        =   -1  'True
                  Caption         =   "&Processo :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   161
                  ToolTipText     =   " Número do processo, documento ou ato concessório ao qual o ajuste está vinculado, se houver."
                  Top             =   700
                  Width           =   780
               End
               Begin VB.Label LblR1050 
                  AutoSize        =   -1  'True
                  Caption         =   "Ajustes de Base de Cálculo :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   159
                  ToolTipText     =   "4.3.18 – Tabela Código de Ajustes de Base de Cálculo das Contribuições"
                  Top             =   400
                  Width           =   2085
               End
            End
            Begin VB.Frame FraSpedFiscal 
               Caption         =   "Sped Fiscal"
               ForeColor       =   &H000000FF&
               Height          =   650
               Left            =   3735
               TabIndex        =   175
               Top             =   3400
               Width           =   6855
               Begin VB.CheckBox ChkRj191 
                  Caption         =   "Enviar registros C191,C495,1700..."
                  ForeColor       =   &H00008000&
                  Height          =   210
                  Left            =   300
                  TabIndex        =   204
                  ToolTipText     =   $"FrmLivCadEmpresa.frx":B708
                  Top             =   410
                  Width           =   3600
               End
               Begin VB.OptionButton OptLayOut 
                  Caption         =   "Único-C170"
                  Height          =   210
                  Index           =   4
                  Left            =   5640
                  TabIndex        =   181
                  Top             =   160
                  Width           =   1170
               End
               Begin VB.OptionButton OptLayOut 
                  Caption         =   "Kamel"
                  Height          =   210
                  Index           =   3
                  Left            =   5640
                  TabIndex        =   180
                  Top             =   380
                  Width           =   840
               End
               Begin VB.OptionButton OptLayOut 
                  Caption         =   "SJ"
                  Height          =   210
                  Index           =   2
                  Left            =   4785
                  TabIndex        =   179
                  Top             =   160
                  Width           =   840
               End
               Begin VB.OptionButton OptLayOut 
                  Caption         =   "ProSoft"
                  Height          =   210
                  Index           =   1
                  Left            =   4785
                  TabIndex        =   178
                  Top             =   380
                  Width           =   840
               End
               Begin VB.OptionButton OptLayOut 
                  Caption         =   "Padrão"
                  Height          =   210
                  Index           =   0
                  Left            =   3900
                  TabIndex        =   177
                  Top             =   160
                  Value           =   -1  'True
                  Width           =   840
               End
               Begin VB.CheckBox ChkCancelados 
                  Caption         =   "Cancelados e Inutilizáveis"
                  ForeColor       =   &H00C000C0&
                  Height          =   210
                  Left            =   300
                  TabIndex        =   176
                  ToolTipText     =   "Válido para todas as empresas"
                  Top             =   200
                  Width           =   3600
               End
            End
            Begin VB.Frame Frame2 
               Caption         =   "Inventário"
               Height          =   630
               Left            =   3720
               TabIndex        =   77
               Top             =   1620
               Width           =   3435
               Begin VB.TextBox TxtGerarEstoqueFiscal 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   3030
                  MaxLength       =   1
                  TabIndex        =   79
                  Top             =   210
                  Width           =   270
               End
               Begin VB.Label LblGerarEstoqueFiscal 
                  AutoSize        =   -1  'True
                  Caption         =   "Gerar Inventário do Estoque Fiscal:"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   78
                  Top             =   210
                  Width           =   2535
               End
            End
            Begin VB.TextBox TxtUltDataNire 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1980
               MaxLength       =   10
               TabIndex        =   88
               Top             =   3750
               Width           =   1200
            End
            Begin VB.TextBox TxtDataNire 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1980
               MaxLength       =   10
               TabIndex        =   86
               Top             =   3450
               Width           =   1200
            End
            Begin VB.TextBox TxtJuntaComercial 
               Height          =   285
               Left            =   1980
               MaxLength       =   30
               TabIndex        =   84
               Top             =   3120
               Width           =   4735
            End
            Begin VB.Frame FraCiap 
               Caption         =   "Ciap"
               ForeColor       =   &H000000FF&
               Height          =   1500
               Left            =   3720
               TabIndex        =   68
               Top             =   150
               Width           =   3435
               Begin VB.TextBox TxtCiapMesAno 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   2565
                  MaxLength       =   4
                  TabIndex        =   76
                  ToolTipText     =   "MêsAno (0111)  Primeira Geração do SPED CIAP"
                  Top             =   1110
                  Width           =   750
               End
               Begin VB.TextBox TxtAprNotaAjus 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3030
                  MaxLength       =   2
                  TabIndex        =   74
                  ToolTipText     =   "(N)ota   (A)juste"
                  Top             =   810
                  Width           =   270
               End
               Begin VB.TextBox TxtAprBemComp 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3030
                  MaxLength       =   2
                  TabIndex        =   72
                  ToolTipText     =   "(B)em  (C)omponente"
                  Top             =   510
                  Width           =   270
               End
               Begin VB.TextBox TxtGeracaoCiap 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   3030
                  MaxLength       =   1
                  TabIndex        =   70
                  Top             =   210
                  Width           =   270
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  Caption         =   "Mês/Ano Primeiro Ciap :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   75
                  Top             =   1110
                  Width           =   1710
               End
               Begin VB.Label Label19 
                  Caption         =   "Apropriação por Nota ou Ajuste :"
                  Height          =   375
                  Left            =   90
                  TabIndex        =   73
                  Top             =   810
                  Width           =   2955
               End
               Begin VB.Label Label18 
                  AutoSize        =   -1  'True
                  Caption         =   "Apropriação pelo Bem ou Componente  :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   71
                  Top             =   510
                  Width           =   2910
               End
               Begin VB.Label LblCatAtendimento 
                  AutoSize        =   -1  'True
                  Caption         =   "Geração do Ciap :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   69
                  Top             =   210
                  Width           =   1305
               End
            End
            Begin VB.Frame FraSped 
               Caption         =   "Sped"
               ForeColor       =   &H000000FF&
               Height          =   2370
               Left            =   150
               TabIndex        =   55
               Top             =   150
               Width           =   3555
               Begin VB.TextBox TxtRioLog 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   3180
                  MaxLength       =   1
                  TabIndex        =   205
                  Top             =   2010
                  Width           =   270
               End
               Begin VB.TextBox TxtGerarC195 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   3180
                  MaxLength       =   1
                  TabIndex        =   67
                  Top             =   1710
                  Width           =   270
               End
               Begin VB.TextBox TxtGerarDifal 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   3180
                  MaxLength       =   1
                  TabIndex        =   65
                  Top             =   1410
                  Width           =   270
               End
               Begin VB.TextBox TxtEnergiaClasse 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   2940
                  MaxLength       =   2
                  TabIndex        =   57
                  ToolTipText     =   "01-Comercial 02-Consumo Próprio 03-Iluminação Pública 04-Industrial 05-Poder Público 06-Residencial 07-Rural 08-Serviço Público"
                  Top             =   210
                  Width           =   510
               End
               Begin VB.TextBox TxtEnergiaTipo 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3090
                  MaxLength       =   2
                  TabIndex        =   59
                  ToolTipText     =   "1-Monofásico 2-Bifásico 3-Trifásico"
                  Top             =   510
                  Width           =   360
               End
               Begin VB.TextBox TxtEnergiaGrupo 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   2940
                  MaxLength       =   2
                  TabIndex        =   61
                  ToolTipText     =   $"FrmLivCadEmpresa.frx":B7A4
                  Top             =   810
                  Width           =   510
               End
               Begin VB.TextBox TxtComunicacaoTipo 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3090
                  MaxLength       =   2
                  TabIndex        =   63
                  ToolTipText     =   "1-Comercial/Industrial 2-Poder Público 3-Residencial/Pessoa física 4-Público 5-Semi-Público 6-Outros"
                  Top             =   1110
                  Width           =   360
               End
               Begin VB.Label LblRioLog 
                  Caption         =   "RioLog:"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   206
                  Top             =   2010
                  Width           =   2175
               End
               Begin VB.Label LblGerarC195 
                  AutoSize        =   -1  'True
                  Caption         =   "Gerar ST Destacada-C195:"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   66
                  Top             =   1710
                  Width           =   1965
               End
               Begin VB.Label LblGerarDifal 
                  AutoSize        =   -1  'True
                  Caption         =   "Gerar Difal e/ou Fecp :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   64
                  Top             =   1410
                  Width           =   1635
               End
               Begin VB.Label Label14 
                  AutoSize        =   -1  'True
                  Caption         =   "&Classe Consumo de Energia Eletrica  :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   56
                  Top             =   210
                  Width           =   2730
               End
               Begin VB.Label Label15 
                  AutoSize        =   -1  'True
                  Caption         =   "&Tipo de Ligação  :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   58
                  Top             =   510
                  Width           =   1275
               End
               Begin VB.Label Label16 
                  AutoSize        =   -1  'True
                  Caption         =   "&Grupo de Tensão   :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   60
                  Top             =   810
                  Width           =   1440
               End
               Begin VB.Label Label17 
                  AutoSize        =   -1  'True
                  Caption         =   "&Tipo de Assinante Comunicação  :"
                  Height          =   210
                  Left            =   90
                  TabIndex        =   62
                  Top             =   1110
                  Width           =   2460
               End
            End
            Begin VB.Label LblUltAltNire 
               AutoSize        =   -1  'True
               Caption         =   "&Ult.Alt.Nire :"
               Height          =   210
               Left            =   270
               TabIndex        =   87
               Top             =   3750
               Width           =   840
            End
            Begin VB.Label LblDataNire 
               AutoSize        =   -1  'True
               Caption         =   "&Data Nire :"
               Height          =   210
               Left            =   270
               TabIndex        =   85
               Top             =   3450
               Width           =   750
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               Caption         =   "&Junta Comercial/NIRE:"
               ForeColor       =   &H000000FF&
               Height          =   210
               Left            =   270
               TabIndex        =   83
               Top             =   3120
               Width           =   1560
            End
         End
         Begin Threed.SSFrame SSFrame4 
            Height          =   4100
            Left            =   -74880
            TabIndex        =   101
            Top             =   350
            Width           =   10700
            _Version        =   65536
            _ExtentX        =   18874
            _ExtentY        =   7232
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.Frame FraSimples 
               Height          =   1155
               Left            =   8790
               TabIndex        =   118
               Top             =   120
               Visible         =   0   'False
               Width           =   1575
               Begin VB.TextBox TxtSimplesCst090 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1110
                  MaxLength       =   1
                  TabIndex        =   120
                  Top             =   780
                  Width           =   270
               End
               Begin VB.Label LblSimples 
                  Caption         =   "Assumir CST 090 e Cfop 5949 para Cfops  5101, 5102, 5405, etc ..."
                  ForeColor       =   &H00800080&
                  Height          =   840
                  Left            =   60
                  TabIndex        =   119
                  Top             =   150
                  Width           =   1380
               End
            End
            Begin VB.TextBox TxtRegApur 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   8130
               MaxLength       =   1
               TabIndex        =   117
               ToolTipText     =   "0-Simples   1-Presumido  2-Lucro Real"
               Top             =   510
               Width           =   285
            End
            Begin VB.Frame Frame3 
               Caption         =   "EFD Icms"
               ForeColor       =   &H000000FF&
               Height          =   1695
               Left            =   6390
               TabIndex        =   149
               Top             =   1830
               Width           =   3015
               Begin VB.TextBox TxtE200 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   1
                  TabIndex        =   151
                  Top             =   240
                  Width           =   270
               End
               Begin VB.TextBox TxtE200_511 
                  Alignment       =   2  'Center
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   8
                  TabIndex        =   153
                  ToolTipText     =   "Código da Tabela 5.1.1 EFD Icms"
                  Top             =   600
                  Width           =   1185
               End
               Begin VB.TextBox TxtE200_54 
                  Alignment       =   2  'Center
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   3
                  TabIndex        =   155
                  ToolTipText     =   "Código da Tabela 5.4 EFD Icms"
                  Top             =   960
                  Width           =   1185
               End
               Begin VB.TextBox TxtE200_Rec 
                  Alignment       =   2  'Center
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   16
                  TabIndex        =   157
                  ToolTipText     =   "Código da Tabela 5.4 EFD Icms"
                  Top             =   1320
                  Width           =   1185
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Gera Bloco E200 :"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   8
                  Left            =   120
                  TabIndex        =   150
                  Top             =   240
                  Width           =   1305
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Cód. Tabela 5.1.1 :"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   7
                  Left            =   120
                  TabIndex        =   152
                  Top             =   600
                  Width           =   1350
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Cód. Tabela 5.4 :"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   6
                  Left            =   120
                  TabIndex        =   154
                  Top             =   960
                  Width           =   1215
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Cód. da Receita:"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   5
                  Left            =   120
                  TabIndex        =   156
                  Top             =   1320
                  Width           =   1185
               End
            End
            Begin VB.Frame Frame1900 
               Caption         =   "Bloco 1900 EFD Icms"
               ForeColor       =   &H000000FF&
               Height          =   2100
               Left            =   3120
               TabIndex        =   138
               Top             =   1800
               Width           =   3015
               Begin VB.TextBox TxtCodReceitaFE 
                  Alignment       =   2  'Center
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   16
                  TabIndex        =   148
                  ToolTipText     =   "Código da Tabela 5.4 EFD Icms - Fora do Estado"
                  Top             =   1650
                  Width           =   1185
               End
               Begin VB.TextBox TxtCodReceita 
                  Alignment       =   2  'Center
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   16
                  TabIndex        =   146
                  ToolTipText     =   "Código da Tabela 5.4 EFD Icms"
                  Top             =   1320
                  Width           =   1185
               End
               Begin VB.TextBox TxtCod54 
                  Alignment       =   2  'Center
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   3
                  TabIndex        =   144
                  ToolTipText     =   "Código da Tabela 5.4 EFD Icms"
                  Top             =   960
                  Width           =   1185
               End
               Begin VB.TextBox TxtCod511 
                  Alignment       =   2  'Center
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   8
                  TabIndex        =   142
                  ToolTipText     =   "Código da Tabela 5.1.1 EFD Icms"
                  Top             =   600
                  Width           =   1185
               End
               Begin VB.TextBox Txt1900 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   1560
                  MaxLength       =   1
                  TabIndex        =   140
                  Top             =   240
                  Width           =   270
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Cód. da Receita FE:"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   9
                  Left            =   120
                  TabIndex        =   147
                  Top             =   1650
                  Width           =   1410
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Cód. da Receita:"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   4
                  Left            =   120
                  TabIndex        =   145
                  Top             =   1320
                  Width           =   1185
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Cód. Tabela 5.4 :"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   3
                  Left            =   120
                  TabIndex        =   143
                  Top             =   960
                  Width           =   1215
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Cód. Tabela 5.1.1 :"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   2
                  Left            =   120
                  TabIndex        =   141
                  Top             =   600
                  Width           =   1350
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Gera Bloco 1900 :"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Index           =   1
                  Left            =   120
                  TabIndex        =   139
                  Top             =   240
                  Width           =   1305
               End
            End
            Begin VB.TextBox TxtDctfCofins 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2040
               MaxLength       =   6
               TabIndex        =   137
               Top             =   2235
               Width           =   945
            End
            Begin VB.TextBox TxtDctfPis 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2040
               MaxLength       =   6
               TabIndex        =   135
               Top             =   1920
               Width           =   945
            End
            Begin VB.TextBox TxtCnae 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1090
               MaxLength       =   7
               TabIndex        =   103
               Top             =   170
               Width           =   800
            End
            Begin VB.TextBox TxtRegTrib 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3960
               MaxLength       =   2
               TabIndex        =   105
               ToolTipText     =   "01-RPA 02-RES 03-RPA/DISPENSADO 04-SIMPLES"
               Top             =   170
               Width           =   400
            End
            Begin VB.TextBox TxtGiaTipo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   8010
               MaxLength       =   2
               TabIndex        =   109
               ToolTipText     =   "01-NORMAL  02-SUBSTITUTIVA   03-COLIGADA"
               Top             =   170
               Width           =   400
            End
            Begin VB.TextBox TxtFederal 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5910
               MaxLength       =   1
               TabIndex        =   107
               ToolTipText     =   "1-SIMPLES 2-EXCESSÃO 3-NORMAL"
               Top             =   170
               Width           =   400
            End
            Begin VB.TextBox TxtModalidade 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1090
               MaxLength       =   1
               TabIndex        =   111
               ToolTipText     =   "0-Iva 1-Pauta 2-Tabela 3-Valor 9-Nenhum"
               Top             =   480
               Width           =   400
            End
            Begin VB.TextBox TxtDeterminacao 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3960
               MaxLength       =   1
               TabIndex        =   113
               ToolTipText     =   "0–Máximo 1-Negativa 2-Positiva 3-Neutra 4-Agregado 5-Pauta 9-Nenhum"
               Top             =   480
               Width           =   400
            End
            Begin VB.TextBox TxtEnquadramentoIpi 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5910
               MaxLength       =   3
               TabIndex        =   115
               Top             =   480
               Width           =   705
            End
            Begin VB.TextBox TxtLucroPresumido 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1590
               MaxLength       =   1
               TabIndex        =   124
               Top             =   1275
               Width           =   270
            End
            Begin VB.Frame FraPresumido 
               Height          =   820
               Left            =   1980
               TabIndex        =   125
               Top             =   945
               Width           =   5955
               Begin VB.TextBox TxtCreditoPisPer 
                  Alignment       =   1  'Right Justify
                  Height          =   285
                  Left            =   1620
                  TabIndex        =   127
                  Top             =   150
                  Width           =   1080
               End
               Begin VB.TextBox TxtCreditoCofinsPer 
                  Alignment       =   1  'Right Justify
                  Height          =   285
                  Left            =   1620
                  TabIndex        =   131
                  Top             =   450
                  Width           =   1080
               End
               Begin VB.TextBox TxtDebitoPisPer 
                  Alignment       =   1  'Right Justify
                  Height          =   285
                  Left            =   4650
                  TabIndex        =   129
                  Top             =   150
                  Width           =   1080
               End
               Begin VB.TextBox TxtDebitoCofinsPer 
                  Alignment       =   1  'Right Justify
                  Height          =   285
                  Left            =   4650
                  TabIndex        =   133
                  Top             =   450
                  Width           =   1080
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "Crédito de PIS :"
                  Height          =   210
                  Index           =   3
                  Left            =   100
                  TabIndex        =   126
                  Top             =   150
                  Width           =   1095
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "Crédito de COFINS :"
                  Height          =   210
                  Index           =   4
                  Left            =   100
                  TabIndex        =   130
                  Top             =   450
                  Width           =   1425
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "Débito de PIS :"
                  Height          =   210
                  Index           =   1
                  Left            =   3120
                  TabIndex        =   128
                  Top             =   150
                  Width           =   1035
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "Débito de COFINS :"
                  Height          =   210
                  Index           =   2
                  Left            =   3090
                  TabIndex        =   132
                  Top             =   450
                  Width           =   1365
               End
            End
            Begin VB.ComboBox TxtCsosn 
               Appearance      =   0  'Flat
               Height          =   285
               ItemData        =   "FrmLivCadEmpresa.frx":B956
               Left            =   1090
               List            =   "FrmLivCadEmpresa.frx":B958
               TabIndex        =   122
               Top             =   790
               Width           =   735
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "Reg.Apuração :"
               Height          =   210
               Left            =   6840
               TabIndex        =   116
               Top             =   510
               Width           =   1140
            End
            Begin VB.Label LblDctfCofins 
               AutoSize        =   -1  'True
               Caption         =   "&Cód.DCTF para COFINS :"
               Height          =   210
               Left            =   180
               TabIndex        =   136
               Top             =   2235
               Width           =   1785
            End
            Begin VB.Label LblDctfPis 
               AutoSize        =   -1  'True
               Caption         =   "&Cód.DCTF para PIS :"
               Height          =   210
               Left            =   180
               TabIndex        =   134
               Top             =   1920
               Width           =   1455
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "&CNAE :"
               Height          =   195
               Left            =   180
               TabIndex        =   102
               Top             =   165
               Width           =   525
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               Caption         =   "Reg.Tributário :"
               Height          =   195
               Left            =   2790
               TabIndex        =   104
               Top             =   170
               Width           =   1095
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "Tipo GIA :"
               Height          =   195
               Index           =   0
               Left            =   6840
               TabIndex        =   108
               Top             =   170
               Width           =   720
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               Caption         =   "Reg.Federal :"
               Height          =   210
               Left            =   4740
               TabIndex        =   106
               Top             =   170
               Width           =   960
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "CSOSN :"
               Height          =   180
               Left            =   180
               TabIndex        =   121
               ToolTipText     =   "Código de Situação da Operação no Simples Nacional"
               Top             =   795
               Width           =   630
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "Modalidade :"
               Height          =   210
               Left            =   180
               TabIndex        =   110
               Top             =   480
               Width           =   900
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               Caption         =   "Determinação :"
               Height          =   210
               Left            =   2820
               TabIndex        =   112
               Top             =   480
               Width           =   1080
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "Enquad. Ipi :"
               Height          =   210
               Left            =   4740
               TabIndex        =   114
               Top             =   480
               Width           =   870
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "Lucro Presumido :"
               ForeColor       =   &H00000000&
               Height          =   210
               Index           =   0
               Left            =   180
               TabIndex        =   123
               Top             =   1290
               Width           =   1305
            End
         End
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "CODIGO-DESCRICAO"
         BeginProperty Font 
            Name            =   "Courier"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   195
         Left            =   300
         TabIndex        =   100
         Top             =   4800
         Width           =   10920
      End
   End
End
Attribute VB_Name = "FrmLivCadEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCadEmpresa As Recordset
Dim TblCadEmpresaAux As Recordset
Dim TblLivCadEmpresa As Recordset
Dim TblLivCadEmpresaAux As Recordset
Dim Codigo As String
Dim TabelaCriada As String
'************************************************** IEST *************************************************************************
Dim ColunaIESTSel As String
Dim WithEvents TblGridLivCadEmpresaIeSt As Recordset
Attribute TblGridLivCadEmpresaIeSt.VB_VarHelpID = -1
'********************************************************************************************************************************
'************************************************* ALIQUOTA *********************************************************************
'********************************************************************************************************************************
Dim ColunaAliquotaSel As String
Dim WithEvents TblGridLivCadEmpresaAliq As Recordset
Attribute TblGridLivCadEmpresaAliq.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '********************************************* IEST *************************************************************************
    TabelaTmp = "LivCadEmpresaIeStTmp"
    IndiceTmp = "Codigo,UF"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    TxtCsosn.AddItem ("000 Não é empresa Simples Federal")
    TxtCsosn.AddItem ("101 Tributada pelo Simples Nacional com permissão de crédito")
    TxtCsosn.AddItem ("102 Tributada pelo Simples Nacional sem permissão de crédito")
    TxtCsosn.AddItem ("103 Isenção do ICMS no Simples Nacional para faixa de receita bruta")
    TxtCsosn.AddItem ("201 Trib. pelo Simples Nac. c\ permissão de crédito e c\ cobrança do ICMS por ST")
    TxtCsosn.AddItem ("202 Trib. pelo Simples Nac. s\ permissão de crédito e c\ cobrança do ICMS por ST")
    TxtCsosn.AddItem ("203 Isento do ICMS no Simples Nac. para faixa de rec. bruta e c\ cobrança do ICMS por ST")
    TxtCsosn.AddItem ("300 Imune")
    TxtCsosn.AddItem ("400 Não tributada pelo Simples Nacional")
    TxtCsosn.AddItem ("500 ICMS cobrado anteriormente por subst. tributária (substituído) ou por antecipação")
    TxtCsosn.AddItem ("900 Outros")
    '********************************************* IEST *************************************************************************
    Set TblGridLivCadEmpresaIeSt = New Recordset
    Gravar.Enabled = False
    '****************************************************************************************************************************
    AjustaLivCadEmpresa
    '****************************************************************************************************************************
    '********************************************* ALIQUOTA *********************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "LivCadEmpresaAliqTmp"
    IndiceTmp = "Codigo, MesAno"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    '********************************************* ALIQUOTA *********************************************************************
    '****************************************************************************************************************************
    Set TblGridLivCadEmpresaAliq = New Recordset
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    PosicionarGrid
    Me.Show
    Ativa_Botao
    '************************************************************************************************************************
    SQL = "SELECT ApenasTributado,NVL(RegApur,'N') AS RegApur FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    If TblConsLivEmpresa("RegApur") = "N" Then
        Set TblConsLivEmpresa = Nothing
        SQL = "SELECT Codigo FROM CadEmpresa Where Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        Ler_Tabela
        TabNavegacao.Tab = 3
        TxtRegApur.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Empresas"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Empresas"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Desativa_Campos
    Gravar.Visible = True
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    CmdOkEfetivar.Visible = False
    TabNavegacao.Tab = 0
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
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Ativa_Campos()
    '********************************************* CADASTRO *********************************************************************
    TxtCodigo.Enabled = True
    TxtNome.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtCep.Enabled = True
    TxtFantasia.Enabled = True
    TxtFone.Enabled = True
    TxtCnpj.Enabled = True
    TxtIE.Enabled = True
    TxtEMail.Enabled = True
    '********************************************* DADOS ************************************************************************
    TxtTipo.Enabled = True
    TxtContato.Enabled = True
    TxtAliquotaPadrao.Enabled = True
    '********************************************* IEST *************************************************************************
    '********************************************* GIA **************************************************************************
    TxtCnae.Enabled = True
    TxtRegTrib.Enabled = True
    TxtRegApur.Enabled = True
    TxtSimplesCst090.Enabled = True
    TxtFederal.Enabled = True
    TxtGiaTipo.Enabled = True
    TxtCsosn.Enabled = True
    TxtDctfPis.Enabled = True
    TxtDctfCofins.Enabled = True
    TxtModalidade.Enabled = True
    TxtDeterminacao.Enabled = True
    TxtEnquadramentoIpi.Enabled = True
    TxtLucroPresumido.Enabled = True
    TxtE200.Enabled = True
    TxtE200_511.Enabled = True
    TxtE200_54.Enabled = True
    TxtE200_Rec.Enabled = True
    TxtCreditoPisPer.Enabled = True
    TxtCreditoCofinsPer.Enabled = True
    TxtDebitoPisPer.Enabled = True
    TxtDebitoCofinsPer.Enabled = True
    Txt1900.Enabled = True
    TxtCod511.Enabled = True
    TxtCod54.Enabled = True
    TxtCodReceita.Enabled = True
    TxtCodReceitaFE.Enabled = True
    '********************************************* OBSERVAÇÃO *******************************************************************
    TxtObservacao.Enabled = True
    '********************************************* SPED *************************************************************************
    TxtEnergiaClasse.Enabled = True
    TxtEnergiaTipo.Enabled = True
    TxtEmpCertificado.Enabled = True
    TxtEnergiaGrupo.Enabled = True
    TxtCiapMesAno.Enabled = True
    TxtComunicacaoTipo.Enabled = True
    TxtR1050.Enabled = True
    TxtR1050_Processo.Enabled = True
    TxtR1050_Descr_Aj_Bc.Enabled = True
    TxtR1050_Info_Compl.Enabled = True
    TxtR1050_Conta.Enabled = True
    TxtGeracaoCiap.Enabled = True
    TxtGerarEstoqueFiscal.Enabled = True
    TxtGerarDifal.Enabled = True
    TxtGerarC195.Enabled = True
    TxtRioLog.Enabled = True
    ChkApenasTributado.Enabled = True
    ChkTributadoC111.Enabled = True
    ChkReduzIcmsM210.Enabled = True
    ChkFiscalC185.Enabled = True
    ChkCfop556.Enabled = True
    TxtPisCofinsCalculo.Enabled = True
    TxtAprBemComp.Enabled = True
    TxtAprNotaAjus.Enabled = True
    TxtJuntaComercial.Enabled = True
    TxtDataNire.Enabled = True
    TxtUltDataNire.Enabled = True
End Sub
Private Sub Desativa_Campos()
    '********************************************* CADASTRO *********************************************************************
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtCep.Enabled = False
    TxtFantasia.Enabled = False
    TxtFone.Enabled = False
    TxtCnpj.Enabled = False
    TxtIE.Enabled = False
    TxtEMail.Enabled = False
    '********************************************* DADOS ************************************************************************
    TxtTipo.Enabled = False
    TxtContato.Enabled = False
    TxtAliquotaPadrao.Enabled = False
    '********************************************* IEST *************************************************************************
    '********************************************* GIA **************************************************************************
    TxtCnae.Enabled = False
    TxtRegTrib.Enabled = False
    TxtRegApur.Enabled = False
    TxtSimplesCst090.Enabled = False
    TxtFederal.Enabled = False
    TxtGiaTipo.Enabled = False
    TxtCsosn.Enabled = False
    TxtDctfPis.Enabled = False
    TxtDctfCofins.Enabled = False
    TxtModalidade.Enabled = False
    TxtDeterminacao.Enabled = False
    TxtEnquadramentoIpi.Enabled = False
    TxtLucroPresumido.Enabled = False
    TxtE200.Enabled = False
    TxtE200_511.Enabled = False
    TxtE200_54.Enabled = False
    TxtE200_Rec.Enabled = False
    TxtCreditoPisPer.Enabled = False
    TxtCreditoCofinsPer.Enabled = False
    TxtDebitoPisPer.Enabled = False
    TxtDebitoCofinsPer.Enabled = False
    Txt1900.Enabled = False
    TxtCod511.Enabled = False
    TxtCod54.Enabled = False
    TxtCodReceita.Enabled = False
    TxtCodReceitaFE.Enabled = False
    '********************************************* OBSERVAÇÃO *******************************************************************
    TxtObservacao.Enabled = False
    '********************************************* SPED *************************************************************************
    TxtEnergiaClasse.Enabled = False
    TxtEnergiaTipo.Enabled = False
    TxtEmpCertificado.Enabled = False
    TxtEnergiaGrupo.Enabled = False
    TxtCiapMesAno.Enabled = False
    TxtComunicacaoTipo.Enabled = False
    TxtR1050.Enabled = False
    TxtR1050_Processo.Enabled = False
    TxtR1050_Descr_Aj_Bc.Enabled = False
    TxtR1050_Info_Compl.Enabled = False
    TxtR1050_Conta.Enabled = False
    TxtGeracaoCiap.Enabled = False
    TxtGerarEstoqueFiscal.Enabled = False
    TxtGerarDifal.Enabled = False
    TxtGerarC195.Enabled = False
    TxtRioLog.Enabled = False
    ChkApenasTributado.Enabled = False
    ChkTributadoC111.Enabled = False
    ChkReduzIcmsM210.Enabled = False
    ChkFiscalC185.Enabled = False
    ChkCfop556.Enabled = False
    TxtPisCofinsCalculo.Enabled = False
    TxtAprBemComp.Enabled = False
    TxtAprNotaAjus.Enabled = False
    TxtJuntaComercial.Enabled = False
    TxtDataNire.Enabled = False
    TxtUltDataNire.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    '********************************************* CADASTRO *********************************************************************
    SQL = "SELECT Tipo FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblCadEmpresa("Codigo"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Tipo = TblCons("Tipo")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblCadEmpresa("Codigo"))
    Set TblCadEmpresaAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadEmpresaAux("Codigo"))) Then TxtCodigo = TblCadEmpresaAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadEmpresaAux("Nome"))) Then TxtNome = TblCadEmpresaAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadEmpresaAux("Endereco"))) Then TxtEndereco = TblCadEmpresaAux("Endereco") Else TxtEndereco = ""
    If Not (IsNull(TblCadEmpresaAux("Numero"))) Then TxtNumero = TblCadEmpresaAux("Numero") Else TxtNumero = ""
    If Not (IsNull(TblCadEmpresaAux("Cep"))) Then TxtCep = TblCadEmpresaAux("Cep") Else TxtCep = ""
    If Not (IsNull(TblCadEmpresaAux("Fantasia"))) Then TxtFantasia = TblCadEmpresaAux("Fantasia") Else TxtFantasia = ""
    If Not (IsNull(TblCadEmpresaAux("Fone"))) Then TxtFone = TblCadEmpresaAux("Fone") Else TxtFone = ""
    If Not (IsNull(TblCadEmpresaAux("Cnpj"))) Then TxtCnpj = TblCadEmpresaAux("Cnpj") Else TxtCnpj = ""
    If Not (IsNull(TblCadEmpresaAux("IE"))) Then TxtIE = TblCadEmpresaAux("IE") Else TxtIE = ""
    If Not (IsNull(TblCadEmpresaAux("Email"))) Then TxtEMail = TblCadEmpresaAux("Email") Else TxtEMail = ""
    '*********************************************************************************************************************
    SQL = " SELECT * FROM Cep" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(MNull(TblCadEmpresaAux("Cep"))) + Chr(13)
    Set TblCep = AbreTabela.SqlSELECT(SQL)
    If Not TblCep.EOF Then
        If (TblCep("UF") = "AM" Or TblCep("UF") = "ES" Or TblCep("UF") = "PA" Or TblCep("UF") = "RS") Then
            Frame1900.Visible = True
        Else
            Frame1900.Visible = False
        End If
    Else
        Frame1900.Visible = False
    End If
    '********************************************* DADOS ************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblCadEmpresa("Codigo"))
    Set TblLivCadEmpresaAux = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (IsNull(TblLivCadEmpresaAux("Codigo"))) Then TxtCodigo = Trim(TblLivCadEmpresaAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblLivCadEmpresaAux("Tipo"))) Then TxtTipo = Trim(TblLivCadEmpresaAux("Tipo")) Else TxtTipo = ""
    If Not (IsNull(TblLivCadEmpresaAux("Contato"))) Then TxtContato = Trim(TblLivCadEmpresaAux("Contato")) Else TxtContato = ""
    If Not (IsNull(TblLivCadEmpresaAux("AliquotaPadrao"))) Then TxtAliquotaPadrao = Trim(TblLivCadEmpresaAux("AliquotaPadrao")) Else TxtAliquotaPadrao = ""
    '********************************************* IEST *************************************************************************
    '********************************************* GIA **************************************************************************
    If Not (IsNull(TblLivCadEmpresaAux("Cnae"))) Then TxtCnae = TblLivCadEmpresaAux("Cnae") Else TxtCnae = ""
    If Not (IsNull(TblLivCadEmpresaAux("RegTrib"))) Then TxtRegTrib = TblLivCadEmpresaAux("RegTrib") Else TxtRegTrib = ""
    If Not (IsNull(TblLivCadEmpresaAux("RegApur"))) Then TxtRegApur = TblLivCadEmpresaAux("RegApur") Else TxtRegApur = ""
    If Not (IsNull(TblLivCadEmpresaAux("SimplesCst090"))) Then TxtSimplesCst090 = TblLivCadEmpresaAux("SimplesCst090") Else TxtSimplesCst090 = ""
    If Not (IsNull(TblLivCadEmpresaAux("Federal"))) Then TxtFederal = TblLivCadEmpresaAux("Federal") Else TxtFederal = ""
    If Not (IsNull(TblLivCadEmpresaAux("GiaTipo"))) Then TxtGiaTipo = TblLivCadEmpresaAux("GiaTipo") Else TxtGiaTipo = ""
    If Not (IsNull(TblLivCadEmpresaAux("Csosn"))) Then TxtCsosn = TblLivCadEmpresaAux("Csosn") Else TxtCsosn = ""
    If Not (IsNull(TblLivCadEmpresaAux("DctfPis"))) Then TxtDctfPis = TblLivCadEmpresaAux("DctfPis") Else TxtDctfPis = ""
    If Not (IsNull(TblLivCadEmpresaAux("DctfCofins"))) Then TxtDctfCofins = TblLivCadEmpresaAux("DctfCofins") Else TxtDctfCofins = ""
    If Not (IsNull(TblLivCadEmpresaAux("Modalidade"))) Then TxtModalidade = TblLivCadEmpresaAux("Modalidade") Else TxtModalidade = ""
    If Not (IsNull(TblLivCadEmpresaAux("Determinacao"))) Then TxtDeterminacao = TblLivCadEmpresaAux("Determinacao") Else TxtDeterminacao = ""
    If Not (IsNull(TblLivCadEmpresaAux("LucroPresumido"))) Then TxtLucroPresumido = Trim(TblLivCadEmpresaAux("LucroPresumido")) Else TxtLucroPresumido = ""
    If Not (IsNull(TblLivCadEmpresaAux("E200"))) Then TxtE200 = Trim(TblLivCadEmpresaAux("E200")) Else TxtE200 = ""
    If Not (IsNull(TblLivCadEmpresaAux("E200_511"))) Then TxtE200_511 = Trim(TblLivCadEmpresaAux("E200_511")) Else TxtE200_511 = ""
    If Not (IsNull(TblLivCadEmpresaAux("E200_54"))) Then TxtE200_54 = Trim(TblLivCadEmpresaAux("E200_54")) Else TxtE200_54 = ""
    If Not (IsNull(TblLivCadEmpresaAux("E200_Rec"))) Then TxtE200_Rec = Trim(TblLivCadEmpresaAux("E200_Rec")) Else TxtE200_Rec = ""
    If Not (IsNull(TblLivCadEmpresaAux("CreditoPisPer"))) Then TxtCreditoPisPer = PFormat(TblLivCadEmpresaAux("CreditoPisPer"), "9#,####") Else TxtCreditoPisPer = ""
    If Not (IsNull(TblLivCadEmpresaAux("CreditoCofinsPer"))) Then TxtCreditoCofinsPer = PFormat(TblLivCadEmpresaAux("CreditoCofinsPer"), "9#,####") Else TxtCreditoCofinsPer = ""
    If Not (IsNull(TblLivCadEmpresaAux("DebitoPisPer"))) Then TxtDebitoPisPer = PFormat(TblLivCadEmpresaAux("DebitoPisPer"), "9#,####") Else TxtDebitoPisPer = ""
    If Not (IsNull(TblLivCadEmpresaAux("DebitoCofinsPer"))) Then TxtDebitoCofinsPer = PFormat(TblLivCadEmpresaAux("DebitoCofinsPer"), "9#,####") Else TxtDebitoCofinsPer = ""
    If Not (IsNull(TblLivCadEmpresaAux("DebitoCofinsPer"))) Then TxtDebitoCofinsPer = PFormat(TblLivCadEmpresaAux("DebitoCofinsPer"), "9#,####") Else TxtDebitoCofinsPer = ""
    If Not (IsNull(TblLivCadEmpresaAux("Gera1900"))) Then Txt1900 = Trim(TblLivCadEmpresaAux("Gera1900")) Else Txt1900 = ""
    If Not (IsNull(TblLivCadEmpresaAux("Cod511"))) Then TxtCod511 = Trim(TblLivCadEmpresaAux("Cod511")) Else TxtCod511 = ""
    If Not (IsNull(TblLivCadEmpresaAux("Cod54"))) Then TxtCod54 = Trim(TblLivCadEmpresaAux("Cod54")) Else TxtCod54 = ""
    If Not (IsNull(TblLivCadEmpresaAux("CodReceita"))) Then TxtCodReceita = Trim(TblLivCadEmpresaAux("CodReceita")) Else TxtCodReceita = ""
    If Not (IsNull(TblLivCadEmpresaAux("CodReceitaFE"))) Then TxtCodReceitaFE = Trim(TblLivCadEmpresaAux("CodReceitaFE")) Else TxtCodReceitaFE = ""
    If Txt1900 = "X" Then
        TxtCod511.Enabled = True
        TxtCod54.Enabled = True
        TxtCodReceita.Enabled = True
        TxtCodReceitaFE.Enabled = True
    Else
        TxtCod511.Enabled = False
        TxtCod54.Enabled = False
        TxtCodReceita.Enabled = False
        TxtCodReceitaFE.Enabled = False
    End If
    If TxtLucroPresumido.Text = "X" Then
       FraPresumido.Visible = True
    Else
       FraPresumido.Visible = False
       TxtCreditoPisPer = ""
       TxtCreditoCofinsPer = ""
       TxtDebitoPisPer = ""
       TxtDebitoCofinsPer = ""
    End If
    '********************************************* OBSERVAÇÃO *******************************************************************
    If Not (IsNull(TblLivCadEmpresaAux("Observacao"))) Then TxtObservacao = Trim(TblLivCadEmpresaAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblLivCadEmpresaAux("EnquadramentoIpi"))) Then TxtEnquadramentoIpi = TblLivCadEmpresaAux("EnquadramentoIpi") Else TxtEnquadramentoIpi = ""
    '********************************************* SPED *************************************************************************
    If Not (IsNull(TblLivCadEmpresaAux("EnergiaClasse"))) Then TxtEnergiaClasse = Trim(TblLivCadEmpresaAux("EnergiaClasse")) Else TxtEnergiaClasse = ""
    If Not (IsNull(TblLivCadEmpresaAux("EnergiaTipo"))) Then TxtEnergiaTipo = Trim(TblLivCadEmpresaAux("EnergiaTipo")) Else TxtEnergiaTipo = ""
    If Not (IsNull(TblLivCadEmpresaAux("EmpCertificado"))) Then TxtEmpCertificado = Trim(TblLivCadEmpresaAux("EmpCertificado")) Else TxtEmpCertificado = ""
    If Not (IsNull(TblLivCadEmpresaAux("EnergiaGrupo"))) Then TxtEnergiaGrupo = Trim(TblLivCadEmpresaAux("EnergiaGrupo")) Else TxtEnergiaGrupo = ""
    If Not (IsNull(TblLivCadEmpresaAux("CiapMesAno"))) Then TxtCiapMesAno = Trim(TblLivCadEmpresaAux("CiapMesAno")) Else TxtCiapMesAno = ""
    If Not (IsNull(TblLivCadEmpresaAux("ComunicacaoTipo"))) Then TxtComunicacaoTipo = Trim(TblLivCadEmpresaAux("ComunicacaoTipo")) Else TxtComunicacaoTipo = ""
    If Not (IsNull(TblLivCadEmpresaAux("R1050"))) Then TxtR1050 = Trim(TblLivCadEmpresaAux("R1050")) Else TxtR1050 = ""
    If Not (IsNull(TblLivCadEmpresaAux("R1050_Processo"))) Then TxtR1050_Processo = Trim(TblLivCadEmpresaAux("R1050_Processo")) Else TxtR1050_Processo = ""
    If Not (IsNull(TblLivCadEmpresaAux("R1050_Descr_Aj_Bc"))) Then TxtR1050_Descr_Aj_Bc = Trim(TblLivCadEmpresaAux("R1050_Descr_Aj_Bc")) Else TxtR1050_Descr_Aj_Bc = ""
    If Not (IsNull(TblLivCadEmpresaAux("R1050_Info_Compl"))) Then TxtR1050_Info_Compl = Trim(TblLivCadEmpresaAux("R1050_Info_Compl")) Else TxtR1050_Info_Compl = ""
    If Not (IsNull(TblLivCadEmpresaAux("R1050_Conta"))) Then TxtR1050_Conta = Trim(TblLivCadEmpresaAux("R1050_Conta")) Else TxtR1050_Conta = ""
    If Not (IsNull(TblLivCadEmpresaAux("GeracaoCiap"))) Then TxtGeracaoCiap = Trim(TblLivCadEmpresaAux("GeracaoCiap")) Else TxtGeracaoCiap = ""
    If Not (IsNull(TblLivCadEmpresaAux("GerarEstoqueFiscal"))) Then TxtGerarEstoqueFiscal = Trim(TblLivCadEmpresaAux("GerarEstoqueFiscal")) Else TxtGerarEstoqueFiscal = ""
    If Not (IsNull(TblLivCadEmpresaAux("GerarDifal"))) Then TxtGerarDifal = Trim(TblLivCadEmpresaAux("GerarDifal")) Else TxtGerarDifal = ""
    If Not (IsNull(TblLivCadEmpresaAux("GerarC195"))) Then TxtGerarC195 = Trim(TblLivCadEmpresaAux("GerarC195")) Else TxtGerarC195 = ""
    If Not (IsNull(TblLivCadEmpresaAux("RioLog"))) Then TxtRioLog = Trim(TblLivCadEmpresaAux("RioLog")) Else TxtRioLog = ""
    ChkApenasTributado.Value = MVal(TblLivCadEmpresaAux("ApenasTributado"))
    ChkTributadoC111.Value = MVal(TblLivCadEmpresaAux("TributadoC111"))
    ChkReduzIcmsM210.Value = MVal(TblLivCadEmpresaAux("ReduzIcmsM210"))
    ChkFiscalC185.Value = MVal(TblLivCadEmpresaAux("FiscalC185"))
    ChkCfop556.Value = MVal(TblLivCadEmpresaAux("CFOP556"))
    If Not (IsNull(TblLivCadEmpresaAux("PisCofinsCalculo"))) Then TxtPisCofinsCalculo = PFormat(TblLivCadEmpresaAux("PisCofinsCalculo"), "#") Else TxtPisCofinsCalculo = PFormat(TblLivCadEmpresaAux("PisCofinsCalculo"), "#")
    If Not (IsNull(TblLivCadEmpresaAux("AprBemComp"))) Then TxtAprBemComp = Trim(TblLivCadEmpresaAux("AprBemComp")) Else TxtAprBemComp = ""
    If Not (IsNull(TblLivCadEmpresaAux("AprNotaAjus"))) Then TxtAprNotaAjus = Trim(TblLivCadEmpresaAux("AprNotaAjus")) Else TxtAprNotaAjus = ""
    If Not (IsNull(TblLivCadEmpresaAux("JuntaComercial"))) Then TxtJuntaComercial = Trim(TblLivCadEmpresaAux("JuntaComercial")) Else TxtJuntaComercial = ""
    If Not (IsNull(TblLivCadEmpresaAux("DataNire"))) Then TxtDataNire = Trim(TblLivCadEmpresaAux("DataNire")) Else TxtDataNire = ""
    If Not (IsNull(TblLivCadEmpresaAux("UltDataNire"))) Then TxtUltDataNire = Trim(TblLivCadEmpresaAux("UltDataNire")) Else TxtUltDataNire = ""
    
    
    ChkCancelados.Value = 0
    If Not (IsNull(TblLivCadEmpresaAux("Cancelados"))) Then ChkCancelados.Value = 1
    ChkRj191.Value = 0
    If Not (IsNull(TblLivCadEmpresaAux("Rj191"))) Then ChkRj191.Value = 1

    OptLayOut(0).Value = True
    If Not (IsNull(TblLivCadEmpresaAux("Prosoft"))) Then OptLayOut(1).Value = True
    If Not (IsNull(TblLivCadEmpresaAux("Sj"))) Then OptLayOut(2).Value = True
    If Not (IsNull(TblLivCadEmpresaAux("Kamel"))) Then OptLayOut(3).Value = True
    If Not (IsNull(TblLivCadEmpresaAux("Unico"))) Then OptLayOut(4).Value = True
    
    Codigo = TxtCodigo
    DescricaoCep
    LblNavegacao = TxtCodigo + " - " + TxtNome + " - " + TxtCnpj
    
    If MVal(TxtRegApur) = 0 Then LblRegime = "SIMPLES NACIONAL"
    If MVal(TxtRegApur) = 1 Then LblRegime = "LUCRO PRESUMIDO"
    If MVal(TxtRegApur) = 2 Then LblRegime = "LUCRO REAL"
    
    If MVal(TxtRegApur) = 0 Then
       FraSimples.Visible = True
    Else
       FraSimples.Visible = False
       TxtSimplesCst090 = ""
    End If
    '****************************************************************************************************************************
    DescricaoSpedEcf
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    '****************************************************************************************************************************
    DisplayIEST
    '****************************************************************************************************************************
    DisplayAliquota
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtCodigo Then Exit Sub
    TabelaCriada = TxtCodigo
    '********************************************* IEST *************************************************************************
    SQL = "DELETE LivCadEmpresaIeStTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivCadEmpresaIeStTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCadEmpresaIeSt " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraIESTDados.Enabled = True
    Else
        FraIESTDados.Enabled = False
    End If
    '****************************************************************************************************************************
    '********************************************* ALIQUOTA *********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCadEmpresaAliqTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO LivCadEmpresaAliqTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " LivCadEmpresaAliq " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraAliquotaDados.Enabled = True
    Else
        FraAliquotaDados.Enabled = False
    End If
End Sub
Private Sub Gravar_Tabela()
    If TxtCodigo = "" Then Exit Sub
    SQL = "SELECT Codigo FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    If TblCadEmpresa.EOF Then
        Opcao = "I"
    End If
    Set TblCadEmpresa = Nothing
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    '********************************************* CADASTRO *********************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    '********************************************* DADOS ************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "A7"
    NCpo = NCpo + 1: Cpo(NCpo) = "Contato": CpoTxt(NCpo) = TxtContato: CpoMas(NCpo) = "A28"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliquotaPadrao": CpoTxt(NCpo) = TxtAliquotaPadrao: CpoMas(NCpo) = "###.###"
    '********************************************* IEST *************************************************************************
    '********************************************* GIA **************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Cnae": CpoTxt(NCpo) = TxtCnae: CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: Cpo(NCpo) = "RegTrib": CpoTxt(NCpo) = TxtRegTrib: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "RegApur": CpoTxt(NCpo) = TxtRegApur: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "SimplesCst090": CpoTxt(NCpo) = TxtSimplesCst090: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Federal": CpoTxt(NCpo) = TxtFederal: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "GiaTipo": CpoTxt(NCpo) = TxtGiaTipo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Csosn": CpoTxt(NCpo) = TxtCsosn: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "DctfPis": CpoTxt(NCpo) = TxtDctfPis: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "DctfCofins": CpoTxt(NCpo) = TxtDctfCofins: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Modalidade": CpoTxt(NCpo) = TxtModalidade: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Determinacao": CpoTxt(NCpo) = TxtDeterminacao: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "EnquadramentoIpi": CpoTxt(NCpo) = TxtEnquadramentoIpi: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "E200": CpoTxt(NCpo) = TxtE200: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "E200_511": CpoTxt(NCpo) = TxtE200_511: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "E200_54": CpoTxt(NCpo) = TxtE200_54: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "E200_Rec": CpoTxt(NCpo) = TxtE200_Rec: CpoMas(NCpo) = "A16"
        
    NCpo = NCpo + 1: Cpo(NCpo) = "LucroPresumido": CpoTxt(NCpo) = TxtLucroPresumido: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoPisPer": CpoTxt(NCpo) = TxtCreditoPisPer: CpoMas(NCpo) = "9#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoCofinsPer": CpoTxt(NCpo) = TxtCreditoCofinsPer: CpoMas(NCpo) = "9#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoPisPer": CpoTxt(NCpo) = TxtDebitoPisPer: CpoMas(NCpo) = "9#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoCofinsPer": CpoTxt(NCpo) = TxtDebitoCofinsPer: CpoMas(NCpo) = "9#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Gera1900": CpoTxt(NCpo) = Txt1900: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cod511": CpoTxt(NCpo) = TxtCod511: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cod54": CpoTxt(NCpo) = TxtCod54: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CodReceita": CpoTxt(NCpo) = TxtCodReceita: CpoMas(NCpo) = "A16"
    NCpo = NCpo + 1: Cpo(NCpo) = "CodReceitaFE": CpoTxt(NCpo) = TxtCodReceitaFE: CpoMas(NCpo) = "A16"
    '********************************************* OBSERVAÇÃO *******************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    '********************************************* SPED *************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "EnergiaClasse": CpoTxt(NCpo) = TxtEnergiaClasse: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "EnergiaTipo": CpoTxt(NCpo) = TxtEnergiaTipo: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpCertificado": CpoTxt(NCpo) = TxtEmpCertificado: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "EnergiaGrupo": CpoTxt(NCpo) = TxtEnergiaGrupo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CiapMesAno": CpoTxt(NCpo) = TxtCiapMesAno: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "ComunicacaoTipo": CpoTxt(NCpo) = TxtComunicacaoTipo: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "R1050": CpoTxt(NCpo) = TxtR1050: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "R1050_Processo": CpoTxt(NCpo) = TxtR1050_Processo: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "R1050_Descr_Aj_Bc": CpoTxt(NCpo) = TxtR1050_Descr_Aj_Bc: CpoMas(NCpo) = "A64"
    NCpo = NCpo + 1: Cpo(NCpo) = "R1050_Info_Compl": CpoTxt(NCpo) = TxtR1050_Info_Compl: CpoMas(NCpo) = "A128"
    NCpo = NCpo + 1: Cpo(NCpo) = "R1050_Conta": CpoTxt(NCpo) = TxtR1050_Conta: CpoMas(NCpo) = "A208"
    NCpo = NCpo + 1: Cpo(NCpo) = "GeracaoCiap": CpoTxt(NCpo) = TxtGeracaoCiap: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "GerarEstoqueFiscal": CpoTxt(NCpo) = TxtGerarEstoqueFiscal: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "GerarDifal": CpoTxt(NCpo) = TxtGerarDifal: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "GerarC195": CpoTxt(NCpo) = TxtGerarC195: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "RioLog": CpoTxt(NCpo) = TxtRioLog: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ApenasTributado": CpoTxt(NCpo) = ChkApenasTributado.Value: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "TributadoC111": CpoTxt(NCpo) = ChkTributadoC111.Value: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "ReduzIcmsM210": CpoTxt(NCpo) = ChkReduzIcmsM210.Value: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "FiscalC185": CpoTxt(NCpo) = ChkFiscalC185.Value: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "CFOP556": CpoTxt(NCpo) = ChkCfop556.Value: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "PisCofinsCalculo": CpoTxt(NCpo) = TxtPisCofinsCalculo: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "AprBemComp": CpoTxt(NCpo) = TxtAprBemComp: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "AprNotaAjus": CpoTxt(NCpo) = TxtAprNotaAjus: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "JuntaComercial": CpoTxt(NCpo) = TxtJuntaComercial: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataNire": CpoTxt(NCpo) = TxtDataNire: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UltDataNire": CpoTxt(NCpo) = TxtUltDataNire: CpoMas(NCpo) = "##/##/####"
    '********************************************* IEST *************************************************************************
    SQL = "DELETE LivCadEmpresaIeSt WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* ALIQUOTA *********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCadEmpresaAliq WHERE Codigo = " + MSqlStr(TxtCodigo)
    AbreTabela.SqlSELECT (SQL)
    If Opcao = "E" Then
        Msg = MsgBox("Deseja realmente efetuar a exclusão dos Dados Auxiliares da Empresa " + TxtCodigo + " ???", vbQuestion + vbYesNo, "Atenção!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = "DELETE LivCadEmpresa WHERE Codigo=" + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
            Screen.MousePointer = 0
            Exit Sub
        End If
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        SQL = "SELECT Max(Codigo) FROM LivCadEmpresa"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxCodigo = 0
        If Not (TblCons.EOF) Then MaxCodigo = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtCodigo) < Val(MaxCodigo) Then TxtCodigo = MaxCodigo
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            CpoTxt(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO LivCadEmpresa(" + Chr(13)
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
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        If Mult = True Then
            '************************************* IEST *************************************************************************
            SQL = "UPDATE LivCadEmpresaIeStTmp SET Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            '************************************* ALIQUOTA *************************************************************************
            SQL = "UPDATE LivCadEmpresaAliq SET Codigo = " + MSqlStr(TxtCodigo)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '***************************************** IEST *************************************************************************
        SQL = "INSERT INTO LivCadEmpresaIeSt "
        SQL = SQL + " SELECT * FROM LivCadEmpresaIeStTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* ALIQUOTA *********************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO LivCadEmpresaAliq "
        SQL = SQL + " SELECT * FROM LivCadEmpresaAliqTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Opcao = "A"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivCadEmpresa SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '   ALTERACAO
        '***************************************** IEST *************************************************************************
        SQL = "INSERT INTO LivCadEmpresaIeSt "
        SQL = SQL + " SELECT * FROM LivCadEmpresaIeStTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '********************************************* ALIQUOTA *********************************************************************
        '****************************************************************************************************************************
        SQL = "INSERT INTO LivCadEmpresaAliq "
        SQL = SQL + " SELECT * FROM LivCadEmpresaAliqTmp WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    '********************************************* CADASTRO *********************************************************************
    LblCepDescricao = ""
    TxtCodigo = ""
    TxtNome = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtCep = ""
    TxtFantasia = ""
    TxtFone = ""
    TxtCnpj = ""
    TxtIE = ""
    TxtEMail = ""
    '********************************************* DADOS ************************************************************************
    TxtTipo = ""
    TxtContato = ""
    TxtAliquotaPadrao = ""
    '********************************************* IEST *************************************************************************
     ScrollIEST = 0
    For A = 0 To 1
        TxtGridIEST(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivCadEmpresaIeStTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCadEmpresaIeSt.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivCadEmpresaIeSt.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIEST.DataSource = TblGridLivCadEmpresaIeSt
    '********************************************* GIA **************************************************************************
    TxtCnae = ""
    TxtRegTrib = ""
    TxtRegApur = ""
    TxtSimplesCst090 = ""
    TxtFederal = ""
    TxtGiaTipo = ""
    TxtCsosn = ""
    TxtDctfPis = ""
    TxtDctfCofins = ""
    TxtModalidade = ""
    TxtDeterminacao = ""
    TxtEnquadramentoIpi = ""
    TxtLucroPresumido = ""
    TxtE200 = ""
    TxtE200_511 = ""
    TxtE200_54 = ""
    TxtE200_Rec = ""
    TxtCreditoPisPer = ""
    TxtCreditoCofinsPer = ""
    TxtDebitoPisPer = ""
    TxtDebitoCofinsPer = ""
    Txt1900 = ""
    TxtCod511 = ""
    TxtCod54 = ""
    TxtCodReceita = ""
    TxtCodReceitaFE = ""
    '********************************************* OBSERVAÇÃO *******************************************************************
    TxtObservacao = ""
    '********************************************* SPED *************************************************************************
    TxtEnergiaClasse = ""
    TxtEnergiaTipo = ""
    TxtEmpCertificado = ""
    TxtEnergiaGrupo = ""
    TxtCiapMesAno = ""
    TxtComunicacaoTipo = ""
    TxtR1050 = ""
    TxtR1050_Processo = ""
    TxtR1050_Descr_Aj_Bc = ""
    TxtR1050_Info_Compl = ""
    TxtR1050_Conta = ""
    TxtGeracaoCiap = ""
    TxtGerarEstoqueFiscal = ""
    TxtGerarDifal = ""
    TxtGerarC195 = ""
    TxtRioLog = ""
    ChkApenasTributado.Value = 0
    ChkTributadoC111.Value = 0
    ChkReduzIcmsM210.Value = 0
    ChkFiscalC185.Value = 0
    ChkCfop556.Value = 0
    TxtPisCofinsCalculo = ""
    TxtAprBemComp = ""
    TxtAprNotaAjus = ""
    TxtJuntaComercial = ""
    TxtDataNire = ""
    TxtUltDataNire = ""
    LblR1050_ContaDescricao = ""
    '****************************************************************************************************************************
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
    LblNavegacao = ""
    '****************************************************************************************************************************
    '********************************************* ALIQUOTA *********************************************************************
    '****************************************************************************************************************************
    ScrollAliquota = 0
    For A = 0 To 1
        TxtGridAliquota(A) = ""
    Next A
    '****************************************************************************************************************************
    On Error Resume Next
    SQL = "DELETE LivCadEmpresaAliqTmp"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCadEmpresaAliq.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridLivCadEmpresaAliq.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridAliquota.DataSource = TblGridLivCadEmpresaAliq
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
Private Sub PosicionarGrid()
    '********************************************* IEST *************************************************************************
    PosL = 400
    ScrollIEST.Min = 0
    ScrollIEST.Value = 0
    ScrollIEST.Max = 0
    For A = 0 To 1
        TxtGridIEST(A).Alignment = DBGridIEST.Columns(A).Alignment
        TxtGridIEST(A).Top = 0
        TxtGridIEST(A).Left = PosL
        TxtGridIEST(A).Width = DBGridIEST.Columns(A).Width
        ScrollIEST.Max = ScrollIEST.Max + DBGridIEST.Columns(A).Width
        PosL = PosL + DBGridIEST.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraIESTPrincipal.Caption = ""
    FraIEST.Caption = ""
    FraIESTBase.Caption = ""
    FraIESTNavega.Caption = ""
    FraIESTDados.Caption = ""
    FraIESTBase.BorderStyle = 0
    FraIESTNavega.BorderStyle = 0
    FraIESTDados.BorderStyle = 0
    FraIESTBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridIEST.Left = 100
    DBGridIEST.Top = 50
    DBGridIEST.Height = 1500
    DBGridIEST.Width = PosL
    '****************************************************************************************************************************
    FraIEST.Left = 100
    FraIEST.Top = 150
    FraIEST.Height = 2800
    FraIEST.Width = 10300
    '****************************************************************************************************************************
    FraIESTBase.Left = 700
    FraIESTBase.Top = 120
    FraIESTBase.Height = 2100
    FraIESTBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraIESTNavega.Left = 0
    FraIESTNavega.Top = 0
    FraIESTNavega.Height = 1550
    FraIESTNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraIESTDados.Left = 0
    FraIESTDados.Top = 1600
    FraIESTDados.Height = 500
    FraIESTDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraIESTBotao.Left = 1000
    FraIESTBotao.Top = 2300
    FraIESTBotao.Height = 400
    FraIESTBotao.Width = 1300
    '****************************************************************************************************************************
    CmdIESTFirst.Left = 100
    CmdIESTFirst.Top = 500
    CmdIESTFirst.Height = 300
    CmdIESTFirst.Width = 300
    '****************************************************************************************************************************
    CmdIESTPrevious.Left = 100
    CmdIESTPrevious.Top = 800
    CmdIESTPrevious.Height = 300
    CmdIESTPrevious.Width = 300
    '****************************************************************************************************************************
    CmdIESTNext.Left = 100
    CmdIESTNext.Top = 1100
    CmdIESTNext.Height = 300
    CmdIESTNext.Width = 300
    '****************************************************************************************************************************
    CmdIESTLast.Left = 100
    CmdIESTLast.Top = 1400
    CmdIESTLast.Height = 300
    CmdIESTLast.Width = 300
    '****************************************************************************************************************************
    CmdIESTScroll.Left = 500
    '****************************************************************************************************************************

    '****************************************************************************************************************************
    '********************************************* ALIQUOTA *********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollAliquota.Min = 0
    ScrollAliquota.Value = 0
    ScrollAliquota.Max = 0
    For A = 0 To 1
        TxtGridAliquota(A).Alignment = DBGridAliquota.Columns(A).Alignment
        TxtGridAliquota(A).Top = 0
        TxtGridAliquota(A).Left = PosL
        TxtGridAliquota(A).Width = DBGridAliquota.Columns(A).Width
        ScrollAliquota.Max = ScrollAliquota.Max + DBGridAliquota.Columns(A).Width
        PosL = PosL + DBGridAliquota.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraAliquotaPrincipal.Caption = ""
    FraAliquota.Caption = ""
    FraAliquotaBase.Caption = ""
    FraAliquotaNavega.Caption = ""
    FraAliquotaDados.Caption = ""
    FraAliquotaBase.BorderStyle = 0
    FraAliquotaNavega.BorderStyle = 0
    FraAliquotaDados.BorderStyle = 0
    FraAliquotaBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridAliquota.Left = 100
    DBGridAliquota.Top = 50
    DBGridAliquota.Height = 1500
    DBGridAliquota.Width = PosL
    '****************************************************************************************************************************
    FraAliquota.Left = 100
    FraAliquota.Top = 150
    FraAliquota.Height = 2800
    FraAliquota.Width = 10300
    '****************************************************************************************************************************
    FraAliquotaBase.Left = 700
    FraAliquotaBase.Top = 120
    FraAliquotaBase.Height = 2100
    FraAliquotaBase.Width = PosL + 100
    '****************************************************************************************************************************
    FraAliquotaNavega.Left = 0
    FraAliquotaNavega.Top = 0
    FraAliquotaNavega.Height = 1550
    FraAliquotaNavega.Width = PosL + 200
    '****************************************************************************************************************************
    FraAliquotaDados.Left = 0
    FraAliquotaDados.Top = 1600
    FraAliquotaDados.Height = 500
    FraAliquotaDados.Width = PosL + 200
    '****************************************************************************************************************************
    FraAliquotaBotao.Left = 1000
    FraAliquotaBotao.Top = 2300
    FraAliquotaBotao.Height = 400
    FraAliquotaBotao.Width = 1300
    '****************************************************************************************************************************
    CmdAliquotaFirst.Left = 100
    CmdAliquotaFirst.Top = 500
    CmdAliquotaFirst.Height = 300
    CmdAliquotaFirst.Width = 300
    '****************************************************************************************************************************
    CmdAliquotaPrevious.Left = 100
    CmdAliquotaPrevious.Top = 800
    CmdAliquotaPrevious.Height = 300
    CmdAliquotaPrevious.Width = 300
    '****************************************************************************************************************************
    CmdAliquotaNext.Left = 100
    CmdAliquotaNext.Top = 1100
    CmdAliquotaNext.Height = 300
    CmdAliquotaNext.Width = 300
    '****************************************************************************************************************************
    CmdAliquotaLast.Left = 100
    CmdAliquotaLast.Top = 1400
    CmdAliquotaLast.Height = 300
    CmdAliquotaLast.Width = 300
    '****************************************************************************************************************************
    CmdAliquotaScroll.Left = 500
    '****************************************************************************************************************************
End Sub
Private Sub ScrollIEST_Change()
    '********************************************* IEST *************************************************************************
    FraIESTNavega.Left = -ScrollIEST.Value
    FraIESTDados.Left = -ScrollIEST.Value
End Sub
Private Sub ScrollAliquota_Change()
    '****************************************************************************************************************************
    '********************************************* ALIQUOTA *********************************************************************
    '****************************************************************************************************************************
    FraAliquotaNavega.Left = -ScrollAliquota.Value
    FraAliquotaDados.Left = -ScrollAliquota.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraIESTDados.Enabled = True
    Else
        FraIESTDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 2 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdIEST_Click (0)
        Else
            CmdIEST(0).SetFocus
        End If
    End If
    If TabNavegacao.Tab = 5 Then
        If Opcao = "I" Or Opcao = "A" Then
            TxtEnergiaClasse.Enabled = True
            TxtEnergiaTipo.Enabled = True
            TxtEnergiaTipo.Enabled = True
            TxtEnergiaGrupo.Enabled = True
            TxtCiapMesAno.Enabled = True
            TxtComunicacaoTipo.Enabled = True
            TxtR1050.Enabled = True
            TxtR1050_Processo.Enabled = True
            TxtR1050_Descr_Aj_Bc.Enabled = True
            TxtR1050_Info_Compl.Enabled = True
            TxtR1050_Conta.Enabled = True
            TxtGeracaoCiap.Enabled = True
            TxtGerarEstoqueFiscal.Enabled = True
            TxtGerarDifal.Enabled = True
            TxtGerarC195.Enabled = True
            TxtRioLog.Enabled = True
            ChkApenasTributado.Enabled = True
            ChkTributadoC111.Enabled = True
            ChkReduzIcmsM210.Enabled = True
            ChkFiscalC185.Enabled = True
            ChkCfop556.Enabled = True
            TxtPisCofinsCalculo.Enabled = True
            TxtAprBemComp.Enabled = True
            TxtAprNotaAjus.Enabled = True
            TxtJuntaComercial.Enabled = True
            TxtDataNire.Enabled = True
            TxtUltDataNire.Enabled = True
            TxtEnergiaClasse.SetFocus
        End If
    End If
    '****************************************************************************************************************************
    If Opcao = "I" Or Opcao = "A" Then
        FraAliquotaDados.Enabled = True
    Else
        FraAliquotaDados.Enabled = False
    End If
    '****************************************************************************************************************************
    If TabNavegacao.Tab = 6 Then
        If Opcao = "I" Or Opcao = "A" Then
            CmdAliquota_Click (0)
        Else
            CmdAliquota(0).SetFocus
        End If
    End If
End Sub
Private Sub Botao_Gravar()
    '********************************************* CADASTRO *********************************************************************
    TabNavegacao.Tab = 0
    '  If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    '  If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    '  If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    '  If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    '  If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    '  If TxtFantasia = "" Then TxtFantasia.SetFocus: Exit Sub
    '  If TxtFone = "" Then TxtFone.SetFocus: Exit Sub
    '  If TxtCnpj = "" Then TxtCnpj.SetFocus: Exit Sub
    '  If TxtIE = "" Then TxtIE.SetFocus: Exit Sub
    '  If TxtEmail = "" Then TxtEmail.SetFocus: Exit Sub
    '********************************************* DADOS ************************************************************************
    TabNavegacao.Tab = 1
    '  If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtContato = "" Then TxtContato.SetFocus: Exit Sub
    '  If TxtAliquotaPadrao = "" Then TxtAliquotaPadrao.SetFocus: Exit Sub
    '********************************************* IEST *************************************************************************
    TabNavegacao.Tab = 2
    '********************************************* GIA **************************************************************************
    TabNavegacao.Tab = 3
    If TxtCnae = "" Then TxtCnae.SetFocus: Exit Sub
    If TxtRegTrib = "" Then TxtRegTrib.SetFocus: Exit Sub
    If TxtRegApur = "" Then TxtRegApur.SetFocus: Exit Sub
    If TxtRegApur <> "0" Then TxtSimplesCst090 = ""
    If TxtFederal = "" Then TxtFederal.SetFocus: Exit Sub
    If TxtGiaTipo = "" Then TxtGiaTipo.SetFocus: Exit Sub
    If TxtCsosn = "" Then TxtCsosn.SetFocus: Exit Sub
    If TxtDctfPis = "" Then TxtDctfPis.SetFocus: Exit Sub
    If TxtDctfCofins = "" Then TxtDctfCofins.SetFocus: Exit Sub
    If TxtModalidade = "" Then TxtModalidade.SetFocus: Exit Sub
    If TxtDeterminacao = "" Then TxtDeterminacao.SetFocus: Exit Sub
    If TxtEnquadramentoIpi = "" Then TxtEnquadramentoIpi.SetFocus: Exit Sub
    If Txt1900 = "X" And (TxtCod511 = "" Or TxtCod54 = "" Or TxtCodReceita = "" Or TxtCodReceitaFE = "") Then
        If TxtCod511 = "" Then
            TxtCod511.SetFocus
            Exit Sub
        End If
        If TxtCod54 = "" Then
            TxtCod54.SetFocus
            Exit Sub
        End If
        If TxtCodReceita = "" Then
            TxtCodReceita.SetFocus
            Exit Sub
        End If
        If TxtCodReceitaFE = "" Then
            TxtCodReceitaFE.SetFocus
            Exit Sub
        End If
    End If
    '********************************************* OBSERVAÇÃO *******************************************************************
    TabNavegacao.Tab = 4
    ' If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    If Opcao <> "C" Then
        Gravar.Enabled = True
        On Error Resume Next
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
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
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
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = "SELECT Count(*) FROM CadEmpresa"
        SQL = SQL + " WHERE Codigo <> '00'" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = "SELECT Codigo FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
        TblCadEmpresa.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadEmpresa.rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de Empresa"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadEmpresa.Show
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
            SQL = "SELECT Codigo FROM CadEmpresa Where Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadEmpresa.EOF) Then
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
    OptCodigo_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    For A = 0 To 1
        TxtGridIEST(A) = ""
    Next A
    For A = 0 To 1
        TxtGridAliquota(A) = ""
    Next A
    Botao_Gravar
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
    TabNavegacao.Tab = 0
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
    TblCadEmpresa.MoveFirst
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
    If TblCadEmpresa.BOF Then Exit Sub
    TblCadEmpresa.MovePrevious
    If TblCadEmpresa.BOF Then Exit Sub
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
    If TblCadEmpresa.EOF Then Exit Sub
    TblCadEmpresa.MoveNext
    If TblCadEmpresa.EOF Then Exit Sub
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
Private Sub TxtCsosn_Click()
    TxtCsosn.Width = 735
    TxtCsosn = Trim(Left(TxtCsosn, 3))
End Sub
Private Sub TxtCsosn_DropDown()
    TxtCsosn.Width = 9550
End Sub

Private Sub Ultimo_Click()
    On Error Resume Next
    TblCadEmpresa.MoveLast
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
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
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
    TblCadEmpresa.MoveFirst
    TblCadEmpresa.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Codigo FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    TblCadEmpresa.MoveFirst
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
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Codigo FROM CadEmpresa  WHERE Codigo <> '00' ORDER BY Nome"
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    TblCadEmpresa.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "I" Then
        SQL = "SELECT Max(CadEmpresa.Codigo) AS Codigo FROM CadEmpresa"
        SQL = SQL + " WHERE Codigo <> '00'" + Chr(13)
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCadEmpresa("Codigo")) Then
            TxtCodigo = "1"
        Else
            TxtCodigo = CStr(Val(TblCadEmpresa("Codigo")) + 1)
        End If
        MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    End If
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
        FrmGridCadEmpresa.Show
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
        If TxtCodigo = "" Then
            Ativa_Botao
            Exit Sub
        End If
        TabNavegacao.Tab = 1
        TxtTipo.SetFocus
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If TxtCodigo = "" Then Exit Sub
    MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = "SELECT Codigo FROM CadEmpresa Where Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadEmpresa.EOF) Then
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
'*********************************************************************************************************************************
'************************************************** CADASTRO *********************************************************************
'*********************************************************************************************************************************
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCep_LostFocus()
    TxtCep.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
    End If
    DescricaoCep
End Sub
Private Sub DescricaoCep()
    CepPadrao = TxtCep: VerCepPadrao
    On Error Resume Next
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) Then TxtBairro = TblCons("Bairro")
    Else
        LblCepDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Não Cadastrado", vbExclamation, "Atenção !!!"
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
End Sub
Private Sub TxtFantasia_GotFocus()
    TxtFantasia.SelStart = 0
    TxtFantasia.SelLength = Len(TxtFantasia)
    TxtFantasia.BackColor = &H80000016
End Sub
Private Sub TxtFantasia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFantasia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFantasia_LostFocus()
    TxtFantasia.BackColor = &H80000005
End Sub
Private Sub TxtFone_GotFocus()
    TxtFone.SelStart = 0
    TxtFone.SelLength = Len(TxtFone)
    TxtFone.BackColor = &H80000016
End Sub
Private Sub TxtFone_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFone_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFone_LostFocus()
    TxtFone.BackColor = &H80000005
End Sub
Private Sub TxtCnpj_GotFocus()
    TxtCnpj.SelStart = 0
    TxtCnpj.SelLength = Len(TxtCnpj)
    TxtCnpj.BackColor = &H80000016
End Sub
Private Sub TxtCnpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCnpj_LostFocus()
    TxtCnpj.BackColor = &H80000005
End Sub
Private Sub TxtIe_GotFocus()
    TxtIE.SelStart = 0
    TxtIE.SelLength = Len(TxtIE)
    TxtIE.BackColor = &H80000016
End Sub
Private Sub TxtIe_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtIe_LostFocus()
    TxtIE.BackColor = &H80000005
End Sub
Private Sub TxtEmail_GotFocus()
    TxtEMail.SelStart = 0
    TxtEMail.SelLength = Len(TxtEMail)
    TxtEMail.BackColor = &H80000016
End Sub
Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}": TabNavegacao.Tab = TabNavegacao.Tab + 1
End Sub
Private Sub TxtEmail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(LCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEMail.BackColor = &H80000005
End Sub
'*********************************************************************************************************************************
'************************************************** DADOS ************************************************************************
'*********************************************************************************************************************************
Private Sub TxtTipo_GotFocus()
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    If TxtTipo <> "" Then
        If Not (TxtTipo = "I" Or TxtTipo = "C" Or TxtTipo = "S" Or TxtTipo = "M") Then TxtTipo.SetFocus
    End If
End Sub
Private Sub TxtAliquotaPadrao_GotFocus()
    TxtAliquotaPadrao.SelStart = 0
    TxtAliquotaPadrao.SelLength = Len(TxtAliquotaPadrao)
    TxtAliquotaPadrao.BackColor = &H80000016
End Sub
Private Sub TxtAliquotaPadrao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAliquotaPadrao = ""
        FocoPoint = True
        Set Foco = Me.TxtAliquotaPadrao
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliquotaPadrao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtAliquotaPadrao_LostFocus()
    TxtAliquotaPadrao.BackColor = &H80000005
    MensStatusBar ""
'    If Len(TxtAliquotaPadrao) <> 0 Then
'        MascTip = "99#,##": MascCpo = TxtAliquotaPadrao: Mascara: TxtAliquotaPadrao = MascRet
'        If Not (MVal(TxtAliquotaPadrao) = 0 Or MVal(TxtAliquotaPadrao) = 2.16 Or MVal(TxtAliquotaPadrao) = 3.1) Then
'            MsgBox "Verifique a Aliquota Padrão: 2,16%  3,10%  ou definida para Super Simples ...", vbExclamation, "Atenção !!!"
'        End If
'    End If
End Sub
Private Sub TxtContato_GotFocus()
    TxtContato.SelStart = 0
    TxtContato.SelLength = Len(TxtContato)
    TxtContato.BackColor = &H80000016
End Sub
Private Sub TxtContato_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContato_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 2: TxtCnae.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtContato_LostFocus()
    TxtContato.BackColor = &H80000005
End Sub
'*********************************************************************************************************************************
'************************************************** GIA **************************************************************************
'*********************************************************************************************************************************
Private Sub TxtCnae_GotFocus()
    TxtCnae.SelStart = 0
    TxtCnae.SelLength = Len(TxtCnae)
    TxtCnae.BackColor = &H80000016
End Sub
Private Sub TxtCnae_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnae_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCnae_LostFocus()
    TxtCnae.BackColor = &H80000005
    If Len(TxtCnae) <> 0 Then
        MascTip = "#######": MascCpo = TxtCnae: Mascara: TxtCnae = MascRet
    End If
End Sub
Private Sub TxtRegTrib_GotFocus()
    TxtRegTrib.SelStart = 0
    TxtRegTrib.SelLength = Len(TxtRegTrib)
    TxtRegTrib.BackColor = &H80000016
End Sub
Private Sub TxtRegTrib_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegTrib = ""
        FocoPoint = True
        Set Foco = Me.TxtRegTrib
        FrmGridRegTribPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegTrib_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegTrib_LostFocus()
    TxtRegTrib.BackColor = &H80000005
    If Len(TxtRegTrib) <> 0 Then
        MascTip = "##": MascCpo = TxtRegTrib: Mascara: TxtRegTrib = MascRet
        If TxtRegTrib > "04" Then TxtRegTrib.SetFocus
    End If
End Sub
Private Sub TxtRegApur_GotFocus()
    TxtRegApur.SelStart = 0
    TxtRegApur.SelLength = Len(TxtRegApur)
    TxtRegApur.BackColor = &H80000016
End Sub
Private Sub TxtRegApur_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegApur = ""
        FocoPoint = True
        Set Foco = Me.TxtRegApur
        FrmGridRegApurPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegApur_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("2") Then KeyAscii = 0
End Sub
Private Sub TxtRegApur_LostFocus()
    TxtRegApur.BackColor = &H80000005
    If Len(TxtRegApur) <> 0 Then
        MascTip = "#": MascCpo = TxtRegApur: Mascara: TxtRegApur = MascRet
    End If
    If MVal(TxtRegApur) = 0 Then LblRegime = "SIMPLES NACIONAL"
    If MVal(TxtRegApur) = 1 Then LblRegime = "LUCRO PRESUMIDO"
    If MVal(TxtRegApur) = 2 Then LblRegime = "LUCRO REAL"
    If MVal(TxtRegApur) = 0 Then
       FraSimples.Visible = True
    Else
       FraSimples.Visible = False
       TxtSimplesCst090 = ""
    End If
End Sub
Private Sub TxtSimplesCst090_GotFocus()
    TxtSimplesCst090.SelStart = 0
    TxtSimplesCst090.SelLength = Len(TxtSimplesCst090)
    TxtSimplesCst090.BackColor = &H80000016
End Sub
Private Sub TxtSimplesCst090_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSimplesCst090_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtSimplesCst090_DblClick: KeyAscii = 0
End Sub
Private Sub TxtSimplesCst090_LostFocus()
    TxtSimplesCst090.BackColor = &H80000005
End Sub
Private Sub TxtSimplesCst090_DblClick()
    If Trim(TxtSimplesCst090) = "" Then TxtSimplesCst090 = "X": Sendkeys "{TAB}": Exit Sub
    If TxtSimplesCst090 = "X" Then TxtSimplesCst090 = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFederal_GotFocus()
    TxtFederal.SelStart = 0
    TxtFederal.SelLength = Len(TxtFederal)
    TxtFederal.BackColor = &H80000016
End Sub
Private Sub TxtFederal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFederal = ""
        FocoPoint = True
        Set Foco = Me.TxtFederal
        FrmGridFederalPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFederal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("1") Or KeyAscii > Asc("3") Then KeyAscii = 0
End Sub

Private Sub TxtGiaTipo_GotFocus()
    TxtGiaTipo.SelStart = 0
    TxtGiaTipo.SelLength = Len(TxtGiaTipo)
    TxtGiaTipo.BackColor = &H80000016
End Sub
Private Sub TxtGiaTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGiaTipo = ""
        FocoPoint = True
        Set Foco = Me.TxtGiaTipo
        FrmGridGiaTipoPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGiaTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtGiaTipo_LostFocus()
    TxtGiaTipo.BackColor = &H80000005
    If Len(TxtGiaTipo) <> 0 Then
        MascTip = "##": MascCpo = TxtGiaTipo: Mascara: TxtGiaTipo = MascRet
        If TxtGiaTipo > "03" Then TxtGiaTipo.SetFocus
    End If
End Sub
Private Sub TxtCsosn_GotFocus()
    TxtCsosn.SelStart = 0
    TxtCsosn.SelLength = Len(TxtCsosn)
    TxtCsosn.BackColor = &H80000016
End Sub
Private Sub TxtCsosn_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCsosn = ""
        FocoPoint = True
        Set Foco = Me.TxtCsosn
        FrmGridCsosnPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCsosn_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCsosn_LostFocus()
    TxtCsosn.BackColor = &H80000005
    If Len(TxtCsosn) <> 0 Then
        MascTip = "###": MascCpo = TxtCsosn: Mascara: TxtCsosn = MascRet
        If Not (TxtCsosn = "000" Or TxtCsosn = "101" Or TxtCsosn = "102" Or TxtCsosn = "103" Or TxtCsosn = "201" Or TxtCsosn = "202" Or TxtCsosn = "203" Or TxtCsosn = "300" Or TxtCsosn = "400" Or TxtCsosn = "500" Or TxtCsosn = "900") Then TxtCsosn.SetFocus
    End If
End Sub
Private Sub TxtDctfPis_GotFocus()
    TxtDctfPis.SelStart = 0
    TxtDctfPis.SelLength = Len(TxtDctfPis)
    TxtDctfPis.BackColor = &H80000016
End Sub
Private Sub TxtDctfPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDctfPis = ""
        FocoPoint = True
        Set Foco = Me.TxtDctfPis
        FrmGridDctfPisPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDctfPis_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDctfPis_LostFocus()
    TxtDctfPis.BackColor = &H80000005
    If Len(TxtDctfPis) <> 0 Then
        MascTip = "######": MascCpo = TxtDctfPis: Mascara: TxtDctfPis = MascRet
    End If
End Sub
Private Sub TxtDctfCofins_GotFocus()
    TxtDctfCofins.SelStart = 0
    TxtDctfCofins.SelLength = Len(TxtDctfCofins)
    TxtDctfCofins.BackColor = &H80000016
End Sub
Private Sub TxtDctfCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDctfCofins = ""
        FocoPoint = True
        Set Foco = Me.TxtDctfCofins
        FrmGridDctfCofinsPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDctfCofins_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDctfCofins_LostFocus()
    TxtDctfCofins.BackColor = &H80000005
    If Len(TxtDctfCofins) <> 0 Then
        MascTip = "######": MascCpo = TxtDctfCofins: Mascara: TxtDctfCofins = MascRet
    End If
End Sub
Private Sub TxtModalidade_GotFocus()
    TxtModalidade.SelStart = 0
    TxtModalidade.SelLength = Len(TxtModalidade)
    TxtModalidade.BackColor = &H80000016
End Sub
Private Sub TxtModalidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtModalidade = ""
        FocoPoint = True
        Set Foco = Me.TxtModalidade
        FrmGridModalidadePadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtModalidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtModalidade_LostFocus()
    TxtModalidade.BackColor = &H80000005
    If Len(TxtModalidade) <> 0 Then
        MascTip = "#": MascCpo = TxtModalidade: Mascara: TxtModalidade = MascRet
        If Not (TxtModalidade = "0" Or TxtModalidade = "1" Or TxtModalidade = "2" Or TxtModalidade = "3" Or TxtModalidade = "9") Then TxtModalidade.SetFocus
    End If
End Sub
Private Sub TxtDeterminacao_GotFocus()
    TxtDeterminacao.SelStart = 0
    TxtDeterminacao.SelLength = Len(TxtDeterminacao)
    TxtDeterminacao.BackColor = &H80000016
End Sub
Private Sub TxtDeterminacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDeterminacao = ""
        FocoPoint = True
        Set Foco = Me.TxtDeterminacao
        FrmGridDeterminacaoPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDeterminacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDeterminacao_LostFocus()
    TxtDeterminacao.BackColor = &H80000005
    If Len(TxtDeterminacao) <> 0 Then
        MascTip = "#": MascCpo = TxtDeterminacao: Mascara: TxtDeterminacao = MascRet
        If Not (TxtDeterminacao = "0" Or TxtDeterminacao = "1" Or TxtDeterminacao = "2" Or TxtDeterminacao = "3" Or TxtDeterminacao = "4" Or TxtDeterminacao = "5" Or TxtDeterminacao = "9") Then TxtDeterminacao.SetFocus
    End If
End Sub
Private Sub TxtEnquadramentoIpi_GotFocus()
    TxtEnquadramentoIpi.SelStart = 0
    TxtEnquadramentoIpi.SelLength = Len(TxtEnquadramentoIpi)
    TxtEnquadramentoIpi.BackColor = &H80000016
End Sub
Private Sub TxtEnquadramentoIpi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEnquadramentoIpi = ""
        FocoPoint = True
        Set Foco = Me.TxtEnquadramentoIpi
        FrmGridEnquadramentoIpiPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEnquadramentoIpi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEnquadramentoIpi_LostFocus()
    TxtEnquadramentoIpi.BackColor = &H80000005
    If Len(TxtEnquadramentoIpi) <> 0 Then
        MascTip = "###": MascCpo = TxtEnquadramentoIpi: Mascara: TxtEnquadramentoIpi = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** OBSERVAÇÕES ******************************************************************
'*********************************************************************************************************************************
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = TabNavegacao.Tab + 1: TxtEnergiaClasse.SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
'*********************************************************************************************************************************
'************************************************** IEST *************************************************************************
'*********************************************************************************************************************************
Private Sub CmdIEST_GotFocus(Index As Integer)
    ScrollIEST.Value = 0
    FraIESTNavega.Left = 0
End Sub
Private Sub CmdIEST_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdIEST_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdIEST(Index).SetFocus
End Sub
Private Sub CmdIEST_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If ColunaIESTSel = "" Then ColunaIESTSel = "UF"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCadEmpresaIeStTmp.UF AS " + DBGridIEST.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivCadEmpresaIeStTmp.IE AS " + DBGridIEST.Columns(1).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " LivCadEmpresaIeStTmp"
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaIESTSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaIESTSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivCadEmpresaIeStTmp.UF"
        Else
            SQL = SQL + " ORDER BY LivCadEmpresaIeStTmp.UF"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivCadEmpresaIeSt.Close
        On Error GoTo 0
        TblGridLivCadEmpresaIeSt.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridIEST.DataSource = TblGridLivCadEmpresaIeSt
        If Not (TblGridLivCadEmpresaIeSt.EOF) Then TblGridLivCadEmpresaIeSt.MoveFirst
        '************************************************************************************************************************
        CmdIESTDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridIEST(0) = "" Then
        TxtGridIEST(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridIEST(0) = "" Then TxtGridIEST(0).SetFocus: Exit Sub
    If TxtGridIEST(1) = "" Then TxtGridIEST(1).SetFocus: Exit Sub
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE LivCadEmpresaIeStTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " UF = " + MSqlStr(TxtGridIEST(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivCadEmpresaIeStTmp (" + Chr(13)
        SQL = SQL + " Codigo" + ", " + Chr(13)
        SQL = SQL + " UF" + ", " + Chr(13)
        SQL = SQL + " IE" + ") " + Chr(13)
        SQL = SQL + " VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIEST(0)) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridIEST(1)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayIEST
    '****************************************************************************************************************************
    For A = 0 To 1
        TxtGridIEST(A) = ""
    Next A
    TxtGridIEST(0).SetFocus
End Sub
Private Sub DisplayIEST()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCadEmpresaIeStTmp.UF AS " + DBGridIEST.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivCadEmpresaIeStTmp.IE AS " + DBGridIEST.Columns(1).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " LivCadEmpresaIeStTmp"
    SQL = SQL + " ORDER BY LivCadEmpresaIeStTmp.UF"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCadEmpresaIeSt.Close
    On Error GoTo 0
    TblGridLivCadEmpresaIeSt.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridIEST.DataSource = TblGridLivCadEmpresaIeSt
    If Not (TblGridLivCadEmpresaIeSt.EOF) Then TblGridLivCadEmpresaIeSt.MoveLast
    '****************************************************************************************************************************
    CmdIESTScroll.Min = 1
    If TblGridLivCadEmpresaIeSt.RecordCount > 2 Then
        CmdIESTScroll.Max = TblGridLivCadEmpresaIeSt.RecordCount
    Else
        CmdIESTScroll.Max = 2
    End If
    CmdIESTScroll.Value = CmdIESTScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdIESTFirst_Click()
    On Error Resume Next
    If Not (TblGridLivCadEmpresaIeSt.EOF) Then TblGridLivCadEmpresaIeSt.MoveFirst
    CmdIESTFirst.SetFocus
    '****************************************************************************************************************************
    CmdIESTScroll.Min = 1
    CmdIESTScroll.Value = 1
    CmdIESTDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIESTPrevious_Click()
    On Error Resume Next
    If Not TblGridLivCadEmpresaIeSt.BOF Then TblGridLivCadEmpresaIeSt.MovePrevious
    If DBGridIEST.Row < 0 Then TblGridLivCadEmpresaIeSt.MoveFirst
    CmdIESTPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdIESTScroll.Value > CmdIESTScroll.Min Then CmdIESTScroll.Value = CmdIESTScroll.Value - 1
    CmdIESTDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIESTNext_Click()
    On Error Resume Next
    If Not TblGridLivCadEmpresaIeSt.EOF Then TblGridLivCadEmpresaIeSt.MoveNext
    If DBGridIEST.Row < 0 Then TblGridLivCadEmpresaIeSt.MoveLast
    CmdIESTNext.SetFocus
    '****************************************************************************************************************************
    If CmdIESTScroll.Value > CmdIESTScroll.Min Then CmdIESTScroll.Value = CmdIESTScroll.Value + 1
    CmdIESTDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdIESTLast_Click()
    On Error Resume Next
    If Not (TblGridLivCadEmpresaIeSt.EOF) Then TblGridLivCadEmpresaIeSt.MoveLast
    CmdIESTLast.SetFocus
    '****************************************************************************************************************************
    CmdIESTScroll.Min = 1
    CmdIESTScroll.Value = CmdIESTScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdIESTScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCadEmpresaIeSt.EOF) Then TblGridLivCadEmpresaIeSt.MoveFirst
    For A = 1 To CmdIESTScroll.Value - 1
        If Not TblGridLivCadEmpresaIeSt.EOF Then TblGridLivCadEmpresaIeSt.MoveNext
    Next A
    If DBGridIEST.Row < 0 Then TblGridLivCadEmpresaIeSt.MoveLast
    CmdIESTDisp
End Sub
Private Sub CmdIESTDisp()
    On Error Resume Next
    ColunaIESTSel = DBGridIEST.Columns(DBGridIEST.SelStartCol).DataField
    CmdIEST(2).ToolTipText = "Classificar por " + ColunaIESTSel
    On Error Resume Next
    For A = 0 To 1
        TxtGridIEST(A) = DBGridIEST.Columns(A)
    Next A
End Sub
Private Sub DBGridIEST_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaIESTSel = DBGridIEST.Columns(DBGridIEST.SelStartCol).DataField
    CmdIEST(2).ToolTipText = "Classificar por " + ColunaIESTSel
    On Error Resume Next
    For A = 0 To 1
        TxtGridIEST(A) = DBGridIEST.Columns(A)
    Next A
    TxtGridIEST(0).SetFocus
End Sub
Private Sub TxtGridIEST_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    TxtGridIEST(Index).SelStart = 0
    TxtGridIEST(Index).SelLength = Len(TxtGridIEST(Index))
    TxtGridIEST(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridIEST(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollIEST.Value = ScrollPosicao
    FraIESTNavega.Left = -ScrollIEST.Value
End Sub
Private Sub TxtGridIEST_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridIEST_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridIEST(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 1 Then
            CmdIEST(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridIEST_LostFocus(Index As Integer)
    Dim Masc(1) As String
    Masc(0) = ""                        'UF
    Masc(1) = ""                        'IE
    TxtGridIEST(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridIEST(0) = "" And FocoPoint = False Then
        For A = 0 To 1
            TxtGridIEST(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridIEST(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridIEST(Index): Mascara: TxtGridIEST(Index) = MascRet
        End If
        If Index = 0 Then
            If Vinculo_UF(TxtGridIEST(Index)) = False Then
                MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                TxtGridIEST(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivCadEmpresaIeStTmp.UF AS " + DBGridIEST.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivCadEmpresaIeStTmp.IE AS " + DBGridIEST.Columns(1).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " LivCadEmpresaIeStTmp"
            SQL = SQL + " WHERE  LivCadEmpresaIeStTmp.UF = " + MSqlStr(TxtGridIEST(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 1
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridIEST(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridIEST(A): Mascara: TxtGridIEST(A) = MascRet
                        End If
                    Else
                        TxtGridIEST(A) = ""
                    End If
                Next A
            End If
            Set TblCons = Nothing
        End If
        If Index = 1 Then
            If Left(TxtGridIEST(1), 1) = "P" Then
                If Left(TxtGridIEST(1), 1) = "P" Then
                    IEB$ = ""
                    For AIE = 1 To Len(TxtGridIEST(1))
                        If Mid(TxtGridIEST(1), AIE, 1) >= "0" And Mid(TxtGridIEST(1), AIE, 1) <= "9" Then
                            IEB$ = IEB$ + Mid(TxtGridIEST(1), AIE, 1)
                        End If
                    Next AIE
                    TxtGridIEST(1) = "P-" + Left(IEB$, 8) + "." + Mid(IEB, 9, 1) + "/" + Mid(IEB, 10, 3)
                End If
                SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtGridIEST(0))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    IeUf = TxtGridIEST(0)
                    IeIns = TxtGridIEST(1)
                    ValidarIE
                    If IeInvalido = False Then TxtGridIEST(1).SetFocus
                End If
                Set TblCons = Nothing
            Else
                IeUf = TxtGridIEST(0)
                IeIns = TxtGridIEST(1)
                ValidarIE
                If IeInvalido = False Then TxtGridIEST(1).SetFocus
            End If
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** SPED *************************************************************************
'*********************************************************************************************************************************
Private Sub TxtEnergiaClasse_GotFocus()
    TxtEnergiaClasse.SelStart = 0
    TxtEnergiaClasse.SelLength = Len(TxtEnergiaClasse)
    TxtEnergiaClasse.BackColor = &H80000016
End Sub
Private Sub TxtEnergiaClasse_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEnergiaClasse_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEnergiaClasse_LostFocus()
    TxtEnergiaClasse.BackColor = &H80000005
    If Len(TxtEnergiaClasse) <> 0 Then
        MascTip = "##": MascCpo = TxtEnergiaClasse: Mascara: TxtEnergiaClasse = MascRet
    End If
End Sub
Private Sub TxtEnergiaTipo_GotFocus()
    TxtEnergiaTipo.SelStart = 0
    TxtEnergiaTipo.SelLength = Len(TxtEnergiaTipo)
    TxtEnergiaTipo.BackColor = &H80000016
End Sub
Private Sub TxtEnergiaTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEnergiaTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEnergiaTipo_LostFocus()
    TxtEnergiaTipo.BackColor = &H80000005
    If Len(TxtEnergiaTipo) <> 0 Then
        MascTip = "#": MascCpo = TxtEnergiaTipo: Mascara: TxtEnergiaTipo = MascRet
    End If
End Sub
Private Sub TxtEmpCertificado_GotFocus()
    TxtEmpCertificado.SelStart = 0
    TxtEmpCertificado.SelLength = Len(TxtEmpCertificado)
    TxtEmpCertificado.BackColor = &H80000016
End Sub
Private Sub TxtEmpCertificado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpCertificado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEmpCertificado_LostFocus()
    TxtEmpCertificado.BackColor = &H80000005
    If Len(TxtEmpCertificado) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpCertificado: Mascara: TxtEmpCertificado = MascRet
        SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpCertificado)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Não Cadastrada", vbExclamation, "Atenção !!!"
            TxtEmpCertificado = ""
            TxtEmpCertificado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEnergiaGrupo_GotFocus()
    TxtEnergiaGrupo.SelStart = 0
    TxtEnergiaGrupo.SelLength = Len(TxtEnergiaGrupo)
    TxtEnergiaGrupo.BackColor = &H80000016
End Sub
Private Sub TxtEnergiaGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEnergiaGrupo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEnergiaGrupo_LostFocus()
    TxtEnergiaGrupo.BackColor = &H80000005
    If Len(TxtEnergiaGrupo) <> 0 Then
        MascTip = "##": MascCpo = TxtEnergiaGrupo: Mascara: TxtEnergiaGrupo = MascRet
    End If
End Sub
Private Sub TxtComunicacaoTipo_GotFocus()
    TxtComunicacaoTipo.SelStart = 0
    TxtComunicacaoTipo.SelLength = Len(TxtComunicacaoTipo)
    TxtComunicacaoTipo.BackColor = &H80000016
End Sub
Private Sub TxtComunicacaoTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComunicacaoTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtComunicacaoTipo_LostFocus()
    TxtComunicacaoTipo.BackColor = &H80000005
    If Len(TxtComunicacaoTipo) <> 0 Then
        MascTip = "#": MascCpo = TxtComunicacaoTipo: Mascara: TxtComunicacaoTipo = MascRet
    End If
End Sub
Private Sub TxtR1050_GotFocus()
    TxtR1050.SelStart = 0
    TxtR1050.SelLength = Len(TxtR1050)
    TxtR1050.BackColor = &H80000016
End Sub
Private Sub TxtR1050_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtR1050_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtR1050_LostFocus()
    TxtR1050.BackColor = &H80000005
    If TxtR1050 = "" Then
        TxtR1050_Processo = ""
        TxtR1050_Descr_Aj_Bc = ""
        TxtR1050_Info_Compl = ""
        TxtR1050_Conta = ""
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If TxtR1050 = "01" Then MsgBox "Vendas canceladas de receitas tributadas em períodos anteriores", , "Sped Contribuições-R1050 ...": GoTo 1000
    If TxtR1050 = "02" Then MsgBox "Devoluções de vendas tributadas em períodos anteriores         ", , "Sped Contribuições-R1050 ...": GoTo 1000
    If TxtR1050 = "21" Then MsgBox "ICMS a recolher sobre Operações próprias                       ", , "Sped Contribuições-R1050 ...": GoTo 1000
    If TxtR1050 = "41" Then MsgBox "Outros valores a excluir, vinculados a decisão judicial        ", , "Sped Contribuições-R1050 ...": GoTo 1000
    If TxtR1050 = "42" Then MsgBox "Outros valores a excluir, não vinculados a decisão judicial    ", , "Sped Contribuições-R1050 ...": GoTo 1000
    Ms = "CÓDIGOS VÁLIDOS" + Chr(13) + Chr(13)
    Ms = Ms + "01-Vendas canceladas de receitas tributadas em períodos anteriores" + Chr(13)
    Ms = Ms + "02-Devoluções de vendas tributadas em períodos anteriores         " + Chr(13)
    Ms = Ms + "21-ICMS a recolher sobre Operações próprias                       " + Chr(13)
    Ms = Ms + "41-Outros valores a excluir, vinculados a decisão judicial        " + Chr(13)
    Ms = Ms + "42-Outros valores a excluir, não vinculados a decisão judicial    " + Chr(13) + Chr(13)
    Ms = Ms + "Deixe em Branco para não Gerar Registro 1050                      "
    MsgBox Ms, , "Sped Contribuições-R1050 ..."
    TxtR1050 = ""
    TxtR1050_Processo = ""
    TxtR1050_Descr_Aj_Bc = ""
    TxtR1050_Info_Compl = ""
    TxtR1050_Conta = ""
    TxtR1050.SetFocus
    Exit Sub
1000
    TxtR1050_Processo.SelStart = 0
    TxtR1050_Processo.SelLength = Len(TxtR1050_Processo)
    TxtR1050_Processo.BackColor = &H80000016
End Sub
Private Sub CmdR1050_Click()
    Ms = "CÓDIGOS VÁLIDOS" + Chr(13) + Chr(13)
    Ms = Ms + "01-Vendas canceladas de receitas tributadas em períodos anteriores" + Chr(13)
    Ms = Ms + "02-Devoluções de vendas tributadas em períodos anteriores         " + Chr(13)
    Ms = Ms + "21-ICMS a recolher sobre Operações próprias                       " + Chr(13)
    Ms = Ms + "41-Outros valores a excluir, vinculados a decisão judicial        " + Chr(13)
    Ms = Ms + "42-Outros valores a excluir, não vinculados a decisão judicial    " + Chr(13) + Chr(13)
    Ms = Ms + "Deixe em Branco para não Gerar Registro 1050                      "
    MsgBox Ms, , "Sped Contribuições-R1050 ...": Exit Sub
End Sub
Private Sub TxtR1050_Processo_GotFocus()
    TxtR1050_Processo.SelStart = 0
    TxtR1050_Processo.SelLength = Len(TxtR1050_Processo)
    TxtR1050_Processo.BackColor = &H80000016
End Sub
Private Sub TxtR1050_Processo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtR1050_Processo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtR1050_Processo_LostFocus()
    TxtR1050_Processo.BackColor = &H80000005
End Sub
Private Sub TxtR1050_Descr_Aj_Bc_GotFocus()
    TxtR1050_Descr_Aj_Bc.SelStart = 0
    TxtR1050_Descr_Aj_Bc.SelLength = Len(TxtR1050_Descr_Aj_Bc)
    TxtR1050_Descr_Aj_Bc.BackColor = &H80000016
End Sub
Private Sub TxtR1050_Descr_Aj_Bc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtR1050_Descr_Aj_Bc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtR1050_Descr_Aj_Bc_LostFocus()
    TxtR1050_Descr_Aj_Bc.BackColor = &H80000005
End Sub
Private Sub TxtR1050_Info_Compl_GotFocus()
    TxtR1050_Info_Compl.SelStart = 0
    TxtR1050_Info_Compl.SelLength = Len(TxtR1050_Info_Compl)
    TxtR1050_Info_Compl.BackColor = &H80000016
End Sub
Private Sub TxtR1050_Info_Compl_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtR1050_Info_Compl_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtR1050_Info_Compl_LostFocus()
    TxtR1050_Info_Compl.BackColor = &H80000005
End Sub
Private Sub TxtR1050_Conta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtR1050_Conta.SelStart = 0
    TxtR1050_Conta.SelLength = Len(TxtR1050_Conta)
    TxtR1050_Conta.BackColor = &H80000016
End Sub
Private Sub TxtR1050_Conta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtR1050_Conta = ""
        FocoPoint = True
        Set Foco = Me.TxtR1050_Conta
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtR1050_Conta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar.SetFocus
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtR1050_Conta_LostFocus()
    MensStatusBar ""
    TxtR1050_Conta.BackColor = &H80000005
    If TxtR1050_Conta <> "" Then
        DescricaoSpedEcf
        SQL = " UPDATE LivCadEmpresa SET R1050_Conta = " + MSqlStr(TxtR1050_Conta)
        AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub DescricaoSpedEcf()
    If TxtR1050_Conta = "" Then Exit Sub
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtR1050_Conta)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblR1050_ContaDescricao.Caption = MNull(TblCons("Descricao"))
        If Left(TxtClassificacao, 1) = "1" Or Left(TxtClassificacao, 1) = "2" Then
            If Left(TxtClassificacao, 1) <> Left(TxtR1050_Conta, 1) Then
               MsgBox "Conta Referencial Diferente da Classificação Contabil", vbExclamation, "Atenção !!!"
            End If
        End If
    Else
        LblR1050_ContaDescricao.Caption = ""
        If TxtR1050_Conta <> "" Then
            MsgBox "SpedEcf Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtR1050_Conta = ""
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtGeracaoCiap_GotFocus()
    TxtGeracaoCiap.SelStart = 0
    TxtGeracaoCiap.SelLength = Len(TxtGeracaoCiap)
    TxtGeracaoCiap.BackColor = &H80000016
End Sub
Private Sub TxtGeracaoCiap_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGeracaoCiap_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtGeracaoCiap_DblClick: KeyAscii = 0
End Sub
Private Sub TxtGeracaoCiap_LostFocus()
    TxtGeracaoCiap.BackColor = &H80000005
End Sub
Private Sub TxtGeracaoCiap_DblClick()
    If Trim(TxtGeracaoCiap) = "" Then TxtGeracaoCiap = "X": Sendkeys "{TAB}": Exit Sub
    If TxtGeracaoCiap = "X" Then TxtGeracaoCiap = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtGerarEstoqueFiscal_GotFocus()
    TxtGerarEstoqueFiscal.SelStart = 0
    TxtGerarEstoqueFiscal.SelLength = Len(TxtGerarEstoqueFiscal)
    TxtGerarEstoqueFiscal.BackColor = &H80000016
End Sub
Private Sub TxtGerarEstoqueFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGerarEstoqueFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtGerarEstoqueFiscal_DblClick: KeyAscii = 0
End Sub
Private Sub TxtGerarEstoqueFiscal_LostFocus()
    TxtGerarEstoqueFiscal.BackColor = &H80000005
End Sub
Private Sub TxtGerarEstoqueFiscal_DblClick()
    If Trim(TxtGerarEstoqueFiscal) = "" Then TxtGerarEstoqueFiscal = "X": Sendkeys "{TAB}": Exit Sub
    If TxtGerarEstoqueFiscal = "X" Then TxtGerarEstoqueFiscal = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtGerarDifal_GotFocus()
    TxtGerarDifal.SelStart = 0
    TxtGerarDifal.SelLength = Len(TxtGerarDifal)
    TxtGerarDifal.BackColor = &H80000016
End Sub
Private Sub TxtGerarDifal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGerarDifal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtGerarDifal_DblClick: KeyAscii = 0
End Sub
Private Sub TxtGerarDifal_LostFocus()
    TxtGerarDifal.BackColor = &H80000005
End Sub
Private Sub TxtGerarDifal_DblClick()
    If Trim(TxtGerarDifal) = "" Then TxtGerarDifal = "X": Sendkeys "{TAB}": Exit Sub
    If TxtGerarDifal = "X" Then TxtGerarDifal = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtGerarC195_GotFocus()
    TxtGerarC195.SelStart = 0
    TxtGerarC195.SelLength = Len(TxtGerarC195)
    TxtGerarC195.BackColor = &H80000016
End Sub
Private Sub TxtGerarC195_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGerarC195_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtGerarC195_DblClick: KeyAscii = 0
End Sub
Private Sub TxtGerarC195_LostFocus()
    TxtGerarC195.BackColor = &H80000005
End Sub
Private Sub TxtGerarC195_DblClick()
    If Trim(TxtGerarC195) = "" Then TxtGerarC195 = "X": Sendkeys "{TAB}": Exit Sub
    If TxtGerarC195 = "X" Then TxtGerarC195 = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtRioLog_GotFocus()
    TxtRioLog.SelStart = 0
    TxtRioLog.SelLength = Len(TxtRioLog)
    TxtRioLog.BackColor = &H80000016
End Sub
Private Sub TxtRioLog_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRioLog_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtRioLog_DblClick: KeyAscii = 0
End Sub
Private Sub TxtRioLog_LostFocus()
    TxtRioLog.BackColor = &H80000005
End Sub
Private Sub TxtRioLog_DblClick()
    If Trim(TxtRioLog) = "" Then TxtRioLog = "X": Sendkeys "{TAB}": Exit Sub
    If TxtRioLog = "X" Then TxtRioLog = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtAprBemComp_GotFocus()
    TxtAprBemComp.SelStart = 0
    TxtAprBemComp.SelLength = Len(TxtAprBemComp)
    TxtAprBemComp.BackColor = &H80000016
End Sub
Private Sub TxtAprBemComp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAprBemComp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If Not (KeyAscii = Asc("B") Or KeyAscii = Asc("C")) Then KeyAscii = 0
End Sub
Private Sub TxtAprBemComp_LostFocus()
    TxtAprBemComp.BackColor = &H80000005
End Sub
Private Sub TxtAprNotaAjus_GotFocus()
    TxtAprNotaAjus.SelStart = 0
    TxtAprNotaAjus.SelLength = Len(TxtAprNotaAjus)
    TxtAprNotaAjus.BackColor = &H80000016
End Sub
Private Sub TxtAprNotaAjus_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAprNotaAjus_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If Not (KeyAscii = Asc("N") Or KeyAscii = Asc("A")) Then KeyAscii = 0
End Sub
Private Sub TxtAprNotaAjus_LostFocus()
    TxtAprNotaAjus.BackColor = &H80000005
End Sub
Private Sub TxtJuntaComercial_GotFocus()
    TxtJuntaComercial.SelStart = 0
    TxtJuntaComercial.SelLength = Len(TxtJuntaComercial)
    TxtJuntaComercial.BackColor = &H80000016
End Sub
Private Sub TxtJuntaComercial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtJuntaComercial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtJuntaComercial_LostFocus()
    TxtJuntaComercial.BackColor = &H80000005
End Sub
Private Sub TxtDataNire_GotFocus()
    If (TxtDataNire = "" Or Val(TxtDataNire) = 0) Then
        TxtDataNire = CStr(TblWorkEmp("Data"))
    End If
    TxtDataNire.SelStart = 0
    TxtDataNire.SelLength = Len(TxtDataNire)
    TxtDataNire.BackColor = &H80000016
End Sub
Private Sub TxtDataNire_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataNire_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataNire_LostFocus()
    TxtDataNire.BackColor = &H80000005
    If Len(TxtDataNire) <> 0 Then
        Set Foco = Me.TxtDataNire
        TxtDataNire = MFormat(TxtDataNire, "##/##/####")
    End If
End Sub
Private Sub TxtUltDataNire_GotFocus()
    If (TxtUltDataNire = "" Or Val(TxtUltDataNire) = 0) Then
        TxtUltDataNire = CStr(TblWorkEmp("Data"))
    End If
    TxtUltDataNire.SelStart = 0
    TxtUltDataNire.SelLength = Len(TxtUltDataNire)
    TxtUltDataNire.BackColor = &H80000016
End Sub
Private Sub TxtUltDataNire_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUltDataNire_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 6: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUltDataNire_LostFocus()
    TxtUltDataNire.BackColor = &H80000005
    If Len(TxtUltDataNire) <> 0 Then
        Set Foco = Me.TxtUltDataNire
        TxtUltDataNire = MFormat(TxtUltDataNire, "##/##/####")
    End If
End Sub
Private Sub TxtLucroPresumido_Change()
    If TxtLucroPresumido.Text = "X" Then
       FraPresumido.Visible = True
       TxtCreditoPisPer = "0,0000"
       TxtCreditoCofinsPer = "0,0000"
       If Not (IsNull(TblLivCadEmpresaAux("DebitoPisPer"))) Then TxtDebitoPisPer = PFormat(TblLivCadEmpresaAux("DebitoPisPer"), "9#,####") Else TxtDebitoPisPer = ""
       If Not (IsNull(TblLivCadEmpresaAux("DebitoCofinsPer"))) Then TxtDebitoCofinsPer = PFormat(TblLivCadEmpresaAux("DebitoCofinsPer"), "9#,####") Else TxtDebitoCofinsPer = ""
       TxtCreditoPisPer.Locked = True
       TxtCreditoCofinsPer.Locked = True
    Else
       FraPresumido.Visible = False
       TxtCreditoPisPer = ""
       TxtCreditoCofinsPer = ""
       TxtDebitoPisPer = ""
       TxtDebitoCofinsPer = ""
    End If
End Sub
Private Sub TxtLucroPresumido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLucroPresumido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtLucroPresumido_DblClick: KeyAscii = 0
End Sub
Private Sub TxtLucroPresumido_LostFocus()
    TxtLucroPresumido.BackColor = &H80000005
End Sub
Private Sub TxtE200_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtE200_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtE200_DblClick: KeyAscii = 0
End Sub
Private Sub TxtE200_LostFocus()
    TxtE200.BackColor = &H80000005
End Sub
Private Sub TxtE200_DblClick()
    If Trim(TxtE200) = "" Then TxtE200 = "X": Sendkeys "{TAB}": Exit Sub
    If TxtE200 = "X" Then TxtE200 = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtE200_511_GotFocus()
    TxtE200_511.SelStart = 0
    TxtE200_511.SelLength = Len(TxtE200_511)
    TxtE200_511.BackColor = &H80000016
End Sub
Private Sub TxtE200_511_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtE200_511_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtE200_511_LostFocus()
    TxtE200_511.BackColor = &H80000005
End Sub
Private Sub TxtE200_54_GotFocus()
    TxtE200_54.SelStart = 0
    TxtE200_54.SelLength = Len(TxtE200_54)
    TxtE200_54.BackColor = &H80000016
End Sub
Private Sub TxtE200_54_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtE200_54_KeyPress(KeyAscii As Integer)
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
Private Sub TxtE200_54_LostFocus()
    TxtE200_54.BackColor = &H80000005
End Sub
Private Sub TxtE200_Rec_GotFocus()
    TxtE200_Rec.SelStart = 0
    TxtE200_Rec.SelLength = Len(TxtE200_Rec)
    TxtE200_Rec.BackColor = &H80000016
End Sub
Private Sub TxtE200_Rec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtE200_Rec_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtE200_Rec_LostFocus()
    TxtE200_Rec.BackColor = &H80000005
End Sub

Private Sub TxtLucroPresumido_DblClick()
    If Trim(TxtLucroPresumido) = "" Then TxtLucroPresumido = "X": Sendkeys "{TAB}": Exit Sub
    If TxtLucroPresumido = "X" Then TxtLucroPresumido = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtCreditoPisPer_GotFocus()
    TxtCreditoPisPer.SelStart = 0
    TxtCreditoPisPer.SelLength = Len(TxtCreditoPisPer)
    TxtCreditoPisPer.BackColor = &H80000016
End Sub
Private Sub TxtCreditoPisPer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoPisPer_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditoPisPer_LostFocus()
    TxtCreditoPisPer.BackColor = &H80000005
    If Len(TxtCreditoPisPer) <> 0 Then
        MascTip = "9#,####": MascCpo = TxtCreditoPisPer: Mascara: TxtCreditoPisPer = MascRet
    End If
End Sub
Private Sub TxtCreditoCofinsPer_GotFocus()
    TxtCreditoCofinsPer.SelStart = 0
    TxtCreditoCofinsPer.SelLength = Len(TxtCreditoCofinsPer)
    TxtCreditoCofinsPer.BackColor = &H80000016
End Sub
Private Sub TxtCreditoCofinsPer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoCofinsPer_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditoCofinsPer_LostFocus()
    TxtCreditoCofinsPer.BackColor = &H80000005
    If Len(TxtCreditoCofinsPer) <> 0 Then
        MascTip = "9#,####": MascCpo = TxtCreditoCofinsPer: Mascara: TxtCreditoCofinsPer = MascRet
    End If
End Sub
Private Sub TxtDebitoPisPer_GotFocus()
    TxtDebitoPisPer.SelStart = 0
    TxtDebitoPisPer.SelLength = Len(TxtDebitoPisPer)
    TxtDebitoPisPer.BackColor = &H80000016
End Sub
Private Sub TxtDebitoPisPer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoPisPer_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoPisPer_LostFocus()
    TxtDebitoPisPer.BackColor = &H80000005
    If Len(TxtDebitoPisPer) <> 0 Then
        MascTip = "9#,####": MascCpo = TxtDebitoPisPer: Mascara: TxtDebitoPisPer = MascRet
    End If
End Sub
Private Sub TxtDebitoCofinsPer_GotFocus()
    TxtDebitoCofinsPer.SelStart = 0
    TxtDebitoCofinsPer.SelLength = Len(TxtDebitoCofinsPer)
    TxtDebitoCofinsPer.BackColor = &H80000016
End Sub
Private Sub TxtDebitoCofinsPer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then: Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoCofinsPer_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoCofinsPer_LostFocus()
    TxtDebitoCofinsPer.BackColor = &H80000005
    If Len(TxtDebitoCofinsPer) <> 0 Then
        MascTip = "9#,####": MascCpo = TxtDebitoCofinsPer: Mascara: TxtDebitoCofinsPer = MascRet
    End If
End Sub
Private Sub TxtCiapMesAno_GotFocus()
    TxtCiapMesAno.SelStart = 0
    TxtCiapMesAno.SelLength = Len(TxtCiapMesAno)
    TxtCiapMesAno.BackColor = &H80000016
End Sub
Private Sub TxtCiapMesAno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCiapMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCiapMesAno_LostFocus()
    TxtCiapMesAno.BackColor = &H80000005
End Sub
Private Sub Txt1900_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub Txt1900_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then Txt1900_DblClick: KeyAscii = 0
End Sub
Private Sub Txt1900_LostFocus()
    Txt1900.BackColor = &H80000005
End Sub
Private Sub Txt1900_DblClick()
    If Trim(Txt1900) = "" Then Txt1900 = "X": Sendkeys "{TAB}": Exit Sub
    If Txt1900 = "X" Then
        Txt1900 = ""
        TxtCod511 = ""
        TxtCod54 = ""
        TxtCodReceita = ""
        TxtCodReceitaFE = ""
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub Txt1900_Change()
    If Txt1900.Text = "X" Then
       TxtCod54.Enabled = True
       TxtCod511.Enabled = True
       TxtCodReceita.Enabled = True
       TxtCodReceitaFE.Enabled = True
    Else
       TxtCod54.Enabled = False
       TxtCod511.Enabled = False
       TxtCodReceita.Enabled = False
       TxtCodReceitaFE.Enabled = False
    End If
End Sub
Private Sub TxtCod511_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCod511 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCod511
        FrmGridLivCodApuracao.Show
    End If
        If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCod511_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCod54_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCod54_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodReceita_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodReceitaFE_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodReceitaFE_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub ChkApenasTributado_Click()
    If TxtCodigo <> "" Then
       SQL = " UPDATE  LivCadEmpresa SET ApenasTributado = " + MSqlStr(PFormat(ChkApenasTributado.Value, "#"))
       AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub ChkTributadoC111_Click()
    If TxtCodigo <> "" Then
       SQL = " UPDATE  LivCadEmpresa SET TributadoC111 = " + MSqlStr(PFormat(ChkTributadoC111.Value, "#"))
       AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub ChkReduzIcmsM210_Click()
    If TxtCodigo <> "" Then
       SQL = " UPDATE  LivCadEmpresa SET ReduzIcmsM210 = " + MSqlStr(PFormat(ChkReduzIcmsM210.Value, "#"))
       AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub ChkFiscalC185_Click()
    If TxtCodigo <> "" Then
       SQL = " UPDATE  LivCadEmpresa SET FiscalC185 = " + MSqlStr(PFormat(ChkFiscalC185.Value, "#"))
       AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub ChkCFOP556_Click()
    If TxtCodigo <> "" Then
       SQL = " UPDATE  LivCadEmpresa SET CFOP556 = " + MSqlStr(PFormat(ChkCfop556.Value, "#"))
       AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub ChkCancelados_Click()
    If TxtCodigo <> "" Then
       If ChkCancelados.Value = 0 Then SQL = " UPDATE  LivCadEmpresa SET Cancelados = " + MSqlStr("")
       If ChkCancelados.Value = 1 Then SQL = " UPDATE  LivCadEmpresa SET Cancelados = " + MSqlStr("X")
       AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub ChkRj191_Click()
    If TxtCodigo <> "" Then
       If ChkRj191.Value = 0 Then SQL = " UPDATE  LivCadEmpresa SET Rj191 = " + MSqlStr("")
       If ChkRj191.Value = 1 Then SQL = " UPDATE  LivCadEmpresa SET Rj191 = " + MSqlStr("X")
       AbreTabela.SqlSELECT (SQL)
    End If
End Sub
Private Sub OptLayOut_Click(Index As Integer)
    If Index = 0 Then SQL = " UPDATE  LivCadEmpresa SET Prosoft = " + MSqlStr("") + ",Sj= " + MSqlStr("") + ",Kamel= " + MSqlStr("") + ",Unico= " + MSqlStr("")
    If Index = 1 Then SQL = " UPDATE  LivCadEmpresa SET Prosoft = " + MSqlStr("X") + ",Sj= " + MSqlStr("") + ",Kamel= " + MSqlStr("") + ",Unico= " + MSqlStr("")
    If Index = 2 Then SQL = " UPDATE  LivCadEmpresa SET Prosoft = " + MSqlStr("") + ",Sj= " + MSqlStr("X") + ",Kamel= " + MSqlStr("") + ",Unico= " + MSqlStr("")
    If Index = 3 Then SQL = " UPDATE  LivCadEmpresa SET Prosoft = " + MSqlStr("") + ",Sj= " + MSqlStr("") + ",Kamel= " + MSqlStr("X") + ",Unico= " + MSqlStr("")
    If Index = 4 Then SQL = " UPDATE  LivCadEmpresa SET Prosoft = " + MSqlStr("") + ",Sj= " + MSqlStr("") + ",Kamel= " + MSqlStr("") + ",Unico= " + MSqlStr("X")
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub TxtPisCofinsCalculo_GotFocus()
    TxtPisCofinsCalculo.SelStart = 0
    TxtPisCofinsCalculo.SelLength = Len(TxtPisCofinsCalculo)
    TxtPisCofinsCalculo.BackColor = &H80000016
End Sub
Private Sub TxtPisCofinsCalculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPisCofinsCalculo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("1") Then KeyAscii = 0
End Sub
Private Sub TxtPisCofinsCalculo_LostFocus()
    TxtPisCofinsCalculo.BackColor = &H80000005
    If Len(TxtPisCofinsCalculo) <> 0 Then
        MascTip = "#": MascCpo = TxtPisCofinsCalculo: Mascara: TxtPisCofinsCalculo = MascRet
    End If
End Sub
Private Sub AjustaLivCadEmpresa()
    SQL = "SELECT Codigo FROM CadEmpresa"
    SQL = SQL + " WHERE Codigo <> '00'" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            SQL = "SELECT Codigo FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblCons("Codigo"))
            Set TblConsLiv = AbreTabela.SqlSELECT(SQL)
            If TblConsLiv.EOF Then
                SQL = ""
                SQL = SQL + " INSERT INTO LIVCADEMPRESA" + Chr(13)
                SQL = SQL + " (CODIGO," + Chr(13)
                SQL = SQL + " TIPO," + Chr(13)
                SQL = SQL + " OBSERVACAO," + Chr(13)
                SQL = SQL + " GIATIPO," + Chr(13)
                SQL = SQL + " REGTRIB," + Chr(13)
                SQL = SQL + " CNAE," + Chr(13)
                SQL = SQL + " CONTATO," + Chr(13)
                SQL = SQL + " ALIQUOTAPADRAO," + Chr(13)
                SQL = SQL + " JUNTACOMERCIAL," + Chr(13)
                SQL = SQL + " ENERGIACLASSE," + Chr(13)
                SQL = SQL + " ENERGIATIPO," + Chr(13)
                SQL = SQL + " ENERGIAGRUPO," + Chr(13)
                SQL = SQL + " COMUNICACAOTIPO," + Chr(13)
                SQL = SQL + " CIAPMesAno," + Chr(13)
                SQL = SQL + " FEDERAL," + Chr(13)
                SQL = SQL + " CSOSN," + Chr(13)
                SQL = SQL + " MODALIDADE," + Chr(13)
                SQL = SQL + " DETERMINACAO," + Chr(13)
                SQL = SQL + " ENQUADRAMENTOIPI," + Chr(13)
                SQL = SQL + " GERACAOCIAP," + Chr(13)
                SQL = SQL + " APRBEMCOMP," + Chr(13)
                SQL = SQL + " APRNOTAAJUS," + Chr(13)
                SQL = SQL + " LUCROPRESUMIDO," + Chr(13)
                SQL = SQL + " CREDITOPISPER," + Chr(13)
                SQL = SQL + " CREDITOCOFINSPER," + Chr(13)
                SQL = SQL + " DEBITOPISPER," + Chr(13)
                SQL = SQL + " DEBITOCOFINSPER," + Chr(13)
                SQL = SQL + " DATANIRE," + Chr(13)
                SQL = SQL + " ULTDATANIRE," + Chr(13)
                SQL = SQL + " INVMES01," + Chr(13)
                SQL = SQL + " INVMES02," + Chr(13)
                SQL = SQL + " INVMES03," + Chr(13)
                SQL = SQL + " INVMES04," + Chr(13)
                SQL = SQL + " INVMES05," + Chr(13)
                SQL = SQL + " INVMES06," + Chr(13)
                SQL = SQL + " INVMES07," + Chr(13)
                SQL = SQL + " INVMES08," + Chr(13)
                SQL = SQL + " INVMES09," + Chr(13)
                SQL = SQL + " INVMES10," + Chr(13)
                SQL = SQL + " INVMES11," + Chr(13)
                SQL = SQL + " INVMES12," + Chr(13)
                SQL = SQL + " GERARESTOQUEFISCAL," + Chr(13)
                SQL = SQL + " GERARESTOQUEFISCALBRT," + Chr(13)
                SQL = SQL + " DCTFPIS," + Chr(13)
                SQL = SQL + " DCTFCOFINS," + Chr(13)
                SQL = SQL + " COD54," + Chr(13)
                SQL = SQL + " CODRECEITA," + Chr(13)
                SQL = SQL + " COD511," + Chr(13)
                SQL = SQL + " GERA1900," + Chr(13)
                SQL = SQL + " E200," + Chr(13)
                SQL = SQL + " E200_511," + Chr(13)
                SQL = SQL + " E200_54," + Chr(13)
                SQL = SQL + " E200_REC," + Chr(13)
                SQL = SQL + " CODRECEITAFE," + Chr(13)
                SQL = SQL + " INVMESTP01," + Chr(13)
                SQL = SQL + " INVMESTP02," + Chr(13)
                SQL = SQL + " INVMESTP03," + Chr(13)
                SQL = SQL + " INVMESTP04," + Chr(13)
                SQL = SQL + " INVMESTP05," + Chr(13)
                SQL = SQL + " INVMESTP06," + Chr(13)
                SQL = SQL + " INVMESTP07," + Chr(13)
                SQL = SQL + " INVMESTP08," + Chr(13)
                SQL = SQL + " INVMESTP09," + Chr(13)
                SQL = SQL + " INVMESTP10," + Chr(13)
                SQL = SQL + " INVMESTP11," + Chr(13)
                SQL = SQL + " INVMESTP12," + Chr(13)
                SQL = SQL + " REGAPUR," + Chr(13)
                SQL = SQL + " APENASTRIBUTADO," + Chr(13)
                SQL = SQL + " TributadoC111," + Chr(13)
                SQL = SQL + " ReduzIcmsM210," + Chr(13)
                SQL = SQL + " GERARDIFAL," + Chr(13)
                SQL = SQL + " GERARC195)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(TblCons("Codigo")) + "," + Chr(13)
                SQL = SQL + " 'C'," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " '01'," + Chr(13)
                SQL = SQL + " '01'," + Chr(13)
                SQL = SQL + " '0000000'," + Chr(13)
                SQL = SQL + " 'NOME DO CONTATO'," + Chr(13)
                SQL = SQL + " 19," + Chr(13)
                SQL = SQL + " '33200144577'," + Chr(13)
                SQL = SQL + " '01'," + Chr(13)
                SQL = SQL + " '2'," + Chr(13)
                SQL = SQL + " '01'," + Chr(13)
                SQL = SQL + " '1'," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " '3'," + Chr(13)
                SQL = SQL + " '000'," + Chr(13)
                SQL = SQL + " '3'," + Chr(13)
                SQL = SQL + " '4'," + Chr(13)
                SQL = SQL + " '999'," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " 0," + Chr(13)
                SQL = SQL + " 0," + Chr(13)
                SQL = SQL + " 0," + Chr(13)
                SQL = SQL + " 0," + Chr(13)
                SQL = SQL + " TO_DATE ('24/12/2008'," + Chr(13)
                SQL = SQL + "  'DD/MM/RRRR')," + Chr(13)
                SQL = SQL + " TO_DATE ('24/12/2008'," + Chr(13)
                SQL = SQL + "  'DD/MM/RRRR')," + Chr(13)
                SQL = SQL + " '12/2015'," + Chr(13)
                SQL = SQL + " '12/2015'," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " '691201'," + Chr(13)
                SQL = SQL + " '585601'," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " '2'," + Chr(13)
                SQL = SQL + " '1'," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " ''," + Chr(13)
                SQL = SQL + " '2'," + Chr(13)
                SQL = SQL + " '1'," + Chr(13)
                SQL = SQL + " 'X')"
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivCadEmpresa SET" + Chr(13)
    SQL = SQL + " ReduzIcmsM210 = '0' " + Chr(13)
    SQL = SQL + " WHERE ReduzIcmsM210 NOT IN ('0','1')" + Chr(13)
    SQL = SQL + " OR    ReduzIcmsM210 IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivCadEmpresa SET" + Chr(13)
    SQL = SQL + " FiscalC185 = '0' " + Chr(13)
    SQL = SQL + " WHERE FiscalC185 NOT IN ('0','1')" + Chr(13)
    SQL = SQL + " OR    FiscalC185 IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivCadEmpresa SET" + Chr(13)
    SQL = SQL + " CFOP556 = '0' " + Chr(13)
    SQL = SQL + " WHERE CFOP556 NOT IN ('0','1')" + Chr(13)
    SQL = SQL + " OR    CFOP556 IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
'************************************************* ALIQUOTA *********************************************************************
'********************************************************************************************************************************
Private Sub CmdAliquota_GotFocus(Index As Integer)
    ScrollAliquota.Value = 0
    FraAliquotaNavega.Left = 0
End Sub
Private Sub CmdAliquota_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdAliquota_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdAliquota(Index).SetFocus
End Sub
Private Sub CmdAliquota_Click(Index As Integer)
    If TxtCodigo = "" Then Exit Sub
    If ColunaAliquotaSel = "" Then ColunaAliquotaSel = "MesAno"
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " LivCadEmpresaAliqTmp.MesAno As " + DBGridAliquota.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " LivCadEmpresaAliqTmp.Aliquota As " + DBGridAliquota.Columns(1).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  LivCadEmpresaAliqTmp" + Chr(13)
        '************************************************************************************************************************
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaAliquotaSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaAliquotaSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",LivCadEmpresaAliqTmp.MesAno"
        Else
            SQL = SQL + " ORDER BY LivCadEmpresaAliqTmp.MesAno"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridLivCadEmpresaAliq.Close
        On Error GoTo 0
        TblGridLivCadEmpresaAliq.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridAliquota.DataSource = TblGridLivCadEmpresaAliq
        If Not (TblGridLivCadEmpresaAliq.EOF) Then TblGridLivCadEmpresaAliq.MoveFirst
        '************************************************************************************************************************
        CmdAliquotaDisp
        '************************************************************************************************************************
        Exit Sub
    End If
    If TxtGridAliquota(0) = "" Then
        TxtGridAliquota(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Not (Opcao = "I" Or Opcao = "A") Then
        MsgBox "Somente para AS Opções : INCLUSÃO/ALTERAÇÃO", vbExclamation, "Atenção"
        Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtGridAliquota(0) = "" Then TxtGridAliquota(0).SetFocus: Exit Sub
    If TxtGridAliquota(1) = "" Then TxtGridAliquota(1).SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE LivCadEmpresaAliqTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " MesAno = " + MSqlStr(TxtGridAliquota(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO LivCadEmpresaAliqTmp (" + Chr(13)
        SQL = SQL + "Codigo" + ", " + Chr(13)
        SQL = SQL + "MesAno" + ", " + Chr(13)
        SQL = SQL + "Aliquota" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridAliquota(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridAliquota(1)) + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayAliquota
    '****************************************************************************************************************************
    For A = 0 To 1
        TxtGridAliquota(A) = ""
    Next A
    TxtGridAliquota(0).SetFocus
End Sub
Private Sub DisplayAliquota()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " LivCadEmpresaAliqTmp.MesAno As " + DBGridAliquota.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " LivCadEmpresaAliqTmp.Aliquota As " + DBGridAliquota.Columns(1).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  LivCadEmpresaAliqTmp" + Chr(13)
    SQL = SQL + " ORDER BY LivCadEmpresaAliqTmp.MesAno"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridLivCadEmpresaAliq.Close
    On Error GoTo 0
    TblGridLivCadEmpresaAliq.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridAliquota.DataSource = TblGridLivCadEmpresaAliq
    If Not (TblGridLivCadEmpresaAliq.EOF) Then TblGridLivCadEmpresaAliq.MoveLast
    '****************************************************************************************************************************
    CmdAliquotaScroll.Min = 1
    If TblGridLivCadEmpresaAliq.RecordCount > 2 Then
        CmdAliquotaScroll.Max = TblGridLivCadEmpresaAliq.RecordCount
    Else
        CmdAliquotaScroll.Max = 2
    End If
    CmdAliquotaScroll.Value = CmdAliquotaScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdAliquotaFirst_Click()
    On Error Resume Next
    If Not (TblGridLivCadEmpresaAliq.EOF) Then TblGridLivCadEmpresaAliq.MoveFirst
    CmdAliquotaFirst.SetFocus
    '****************************************************************************************************************************
    CmdAliquotaScroll.Min = 1
    CmdAliquotaScroll.Value = 1
    CmdAliquotaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdAliquotaPrevious_Click()
    On Error Resume Next
    If Not TblGridLivCadEmpresaAliq.BOF Then TblGridLivCadEmpresaAliq.MovePrevious
    If DBGridAliquota.Row < 0 Then TblGridLivCadEmpresaAliq.MoveFirst
    CmdAliquotaPrevious.SetFocus
    '****************************************************************************************************************************
    If CmdAliquotaScroll.Value > CmdAliquotaScroll.Min Then CmdAliquotaScroll.Value = CmdAliquotaScroll.Value - 1
    CmdAliquotaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdAliquotaNext_Click()
    On Error Resume Next
    If Not TblGridLivCadEmpresaAliq.EOF Then TblGridLivCadEmpresaAliq.MoveNext
    If DBGridAliquota.Row < 0 Then TblGridLivCadEmpresaAliq.MoveLast
    CmdAliquotaNext.SetFocus
    '****************************************************************************************************************************
    If CmdAliquotaScroll.Value < CmdAliquotaScroll.Max Then CmdAliquotaScroll.Value = CmdAliquotaScroll.Value + 1
    CmdAliquotaDisp
    '****************************************************************************************************************************
End Sub
Private Sub CmdAliquotaLast_Click()
    On Error Resume Next
    If Not (TblGridLivCadEmpresaAliq.EOF) Then TblGridLivCadEmpresaAliq.MoveLast
    CmdAliquotaLast.SetFocus
    '****************************************************************************************************************************
    CmdAliquotaScroll.Min = 1
    CmdAliquotaScroll.Value = CmdAliquotaScroll.Max
    '****************************************************************************************************************************
End Sub
Private Sub CmdAliquotaScroll_Scroll()
    On Error Resume Next
    If Not (TblGridLivCadEmpresaAliq.EOF) Then TblGridLivCadEmpresaAliq.MoveFirst
    For A = 1 To CmdAliquotaScroll.Value - 1
        If Not TblGridLivCadEmpresaAliq.EOF Then TblGridLivCadEmpresaAliq.MoveNext
    Next A
    If DBGridAliquota.Row < 0 Then TblGridLivCadEmpresaAliq.MoveLast
    CmdAliquotaDisp
End Sub
Private Sub CmdAliquotaDisp()
    On Error Resume Next
    ColunaAliquotaSel = DBGridAliquota.Columns(DBGridAliquota.SelStartCol).DataField
    CmdAliquota(2).ToolTipText = "Classificar por " + ColunaAliquotaSel
    On Error Resume Next
    For A = 0 To 1
        TxtGridAliquota(A) = DBGridAliquota.Columns(A)
    Next A
End Sub
Private Sub DBGridAliquota_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaAliquotaSel = DBGridAliquota.Columns(DBGridAliquota.SelStartCol).DataField
    CmdAliquota(2).ToolTipText = "Classificar por " + ColunaAliquotaSel
    On Error Resume Next
    For A = 0 To 1
        TxtGridAliquota(A) = DBGridAliquota.Columns(A)
    Next A
    TxtGridAliquota(0).SetFocus
End Sub
Private Sub TxtGridAliquota_GotFocus(Index As Integer)
    '****************************************************************************************************************************
    If Index = 0 Then
        If (TxtGridAliquota(Index) = "" Or Val(TxtGridAliquota(Index)) = 0) Then
            TxtGridAliquota(Index) = Format(TblWorkEmp("Data"), "MMYY")
        End If
    End If
    '****************************************************************************************************************************
    TxtGridAliquota(Index).SelStart = 0
    TxtGridAliquota(Index).SelLength = Len(TxtGridAliquota(Index))
    TxtGridAliquota(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridAliquota(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollAliquota.Value = ScrollPosicao
    FraAliquotaNavega.Left = -ScrollAliquota.Value
End Sub
Private Sub TxtGridAliquota_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridAliquota_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridAliquota(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        If Index = 1 Then
            CmdAliquota(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
    If Index = 1 Then
        If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
        If KeyAscii = Asc(",") Then Exit Sub
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridAliquota_LostFocus(Index As Integer)
    Dim Masc(1) As String
    Masc(0) = "####"                    'MesAno
    Masc(1) = "99#,##"                  'Aliquota
    TxtGridAliquota(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridAliquota(0) = "" And FocoPoint = False Then
        For A = 0 To 1
            TxtGridAliquota(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridAliquota(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridAliquota(Index): Mascara: TxtGridAliquota(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " LivCadEmpresaAliqTmp.MesAno As " + DBGridAliquota.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " LivCadEmpresaAliqTmp.Aliquota As " + DBGridAliquota.Columns(1).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  LivCadEmpresaAliqTmp" + Chr(13)
            SQL = SQL + " WHERE LivCadEmpresaAliqTmp.MesAno = " + MSqlStr(TxtGridAliquota(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 1
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridAliquota(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridAliquota(A): Mascara: TxtGridAliquota(A) = MascRet
                        End If
                    Else
                        TxtGridAliquota(A) = ""
                    End If
                Next A
                Set TblCons = Nothing
            End If
        End If
        If Index = 0 Then
           If Left(TxtGridAliquota(Index), 2) < "01" Or Left(TxtGridAliquota(Index), 2) > "12" Or Right(TxtGridAliquota(Index), 2) > Format(TblWorkEmp("Data"), "YY") Then
                 MsgBox "Invalido", vbInformation, "Atenção"
                 TxtGridAliquota(Index).SetFocus
                 Exit Sub
            End If
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub






