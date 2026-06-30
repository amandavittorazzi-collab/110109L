VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCadCliente 
   AutoRedraw      =   -1  'True
   Caption         =   "Cadastro de Clientes"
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
   Icon            =   "frmcadcliente.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   150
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
         NumButtons      =   17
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
            Key             =   "CmdLimite"
            Object.ToolTipText     =   "Ateração de Limites"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAtivar"
            Object.ToolTipText     =   "Ativar Cartão para Cliente"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdFinal"
            Object.ToolTipText     =   "Desmarcar Transito"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdTipo"
            Object.ToolTipText     =   "Tipos de Clientes"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReSize"
            Object.ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
            ImageIndex      =   13
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Frame FraPrincipal 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5985
      Left            =   60
      TabIndex        =   0
      Top             =   390
      Width           =   11355
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10770
         TabIndex        =   166
         ToolTipText     =   "Efetivar"
         Top             =   4620
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   1
         Picture         =   "frmcadcliente.frx":030A
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   141
         Top             =   5160
         Width           =   11205
         _Version        =   65536
         _ExtentX        =   19764
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   142
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "frmcadcliente.frx":0BE4
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   143
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "frmcadcliente.frx":1336
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   144
         Top             =   5160
         Visible         =   0   'False
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4020
         TabIndex        =   145
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "frmcadcliente.frx":1A88
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   146
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AutoSize        =   2
         Picture         =   "frmcadcliente.frx":21DA
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   147
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "frmcadcliente.frx":292C
      End
      Begin VB.OptionButton OptCartao 
         Caption         =   "Cartao"
         Height          =   195
         Left            =   5550
         TabIndex        =   148
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   149
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10320
         Top             =   5520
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
         Left            =   9570
         Top             =   5490
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   14
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":2EC6
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":31E2
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":34FE
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":381A
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":40F6
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":4412
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":4866
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":4CBA
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":4FD6
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":52F0
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":5614
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":5934
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":5C50
               Key             =   ""
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmcadcliente.frx":652A
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4485
         Left            =   90
         TabIndex        =   1
         Top             =   120
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   7911
         _Version        =   393216
         Tabs            =   8
         Tab             =   3
         TabsPerRow      =   8
         TabHeight       =   503
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Pessoais"
         TabPicture(0)   =   "frmcadcliente.frx":6844
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "FramPessoal"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Profissionais"
         TabPicture(1)   =   "frmcadcliente.frx":6860
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraProfissional"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Outras Rendas"
         TabPicture(2)   =   "frmcadcliente.frx":687C
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraOutrasRendas"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Conjuge"
         TabPicture(3)   =   "frmcadcliente.frx":6898
         Tab(3).ControlEnabled=   -1  'True
         Tab(3).Control(0)=   "FraConjuge"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Ref. Comerciais"
         TabPicture(4)   =   "frmcadcliente.frx":68B4
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "FraRefComl"
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "Ref.Bancárias"
         TabPicture(5)   =   "frmcadcliente.frx":68D0
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "FraRefBanco"
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "Histórico"
         TabPicture(6)   =   "frmcadcliente.frx":68EC
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "FraHistorico"
         Tab(6).ControlCount=   1
         TabCaption(7)   =   "Crédito"
         TabPicture(7)   =   "frmcadcliente.frx":6908
         Tab(7).ControlEnabled=   0   'False
         Tab(7).Control(0)=   "FraCC"
         Tab(7).ControlCount=   1
         Begin VB.Frame FraCC 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   -74760
            TabIndex        =   164
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.TextBox TxtMotivoObs 
               Height          =   1455
               Left            =   2025
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   160
               Tag             =   "7"
               Top             =   1980
               Width           =   8100
            End
            Begin VB.TextBox TxtMotivo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1140
               MaxLength       =   3
               TabIndex        =   157
               Tag             =   "7"
               Top             =   400
               Width           =   525
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               Caption         =   "Observações  :"
               Height          =   210
               Left            =   375
               TabIndex        =   159
               Top             =   1980
               Width           =   1125
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               Caption         =   "Motivo :"
               Height          =   210
               Left            =   375
               TabIndex        =   156
               Top             =   400
               Width           =   555
            End
            Begin VB.Label LblMotivoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   1365
               Left            =   2025
               TabIndex        =   158
               Tag             =   "7"
               Top             =   405
               Width           =   8100
            End
         End
         Begin VB.Frame FraHistorico 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   -74850
            TabIndex        =   127
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.ListBox ListaLimite 
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1320
               Left            =   3780
               TabIndex        =   155
               Tag             =   "6"
               Top             =   1920
               Width           =   6900
            End
            Begin VB.TextBox TxtHistorico 
               Height          =   1305
               Left            =   1200
               Locked          =   -1  'True
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   129
               Tag             =   "6"
               Top             =   330
               Width           =   9255
            End
            Begin VB.TextBox TxtInclusao 
               Height          =   285
               Left            =   1200
               TabIndex        =   135
               Tag             =   "6"
               Top             =   2520
               Width           =   1155
            End
            Begin VB.TextBox TxtTipo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   2
               TabIndex        =   139
               Tag             =   "6"
               Top             =   3120
               Width           =   315
            End
            Begin VB.Frame FraCartaoCom 
               Caption         =   "Cartão:"
               Height          =   555
               Left            =   1200
               TabIndex        =   130
               Top             =   1890
               Width           =   2475
               Begin VB.TextBox TxtCartaoCom 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   660
                  MaxLength       =   1
                  TabIndex        =   131
                  Tag             =   "6"
                  Top             =   180
                  Width           =   345
               End
               Begin VB.Label Label17 
                  AutoSize        =   -1  'True
                  Caption         =   "(L)oja"
                  Height          =   210
                  Left            =   1110
                  TabIndex        =   132
                  Top             =   180
                  Width           =   420
               End
               Begin VB.Label Label16 
                  AutoSize        =   -1  'True
                  Caption         =   "(C)liente"
                  Height          =   210
                  Left            =   1650
                  TabIndex        =   133
                  Top             =   180
                  Width           =   600
               End
            End
            Begin VB.Label Label21 
               BackColor       =   &H8000000D&
               Caption         =   "   DATA     HORA   USUARIO             ANTERIOR         ATUAL"
               BeginProperty Font 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   195
               Left            =   3780
               TabIndex        =   161
               Top             =   1710
               Width           =   6900
            End
            Begin VB.Label LblHistorico 
               AutoSize        =   -1  'True
               Caption         =   "Histórico :"
               Height          =   210
               Left            =   120
               TabIndex        =   128
               Top             =   270
               Width           =   720
            End
            Begin VB.Label LblInclusao 
               AutoSize        =   -1  'True
               Caption         =   "Inclusão :"
               Height          =   210
               Left            =   120
               TabIndex        =   134
               Top             =   2520
               Width           =   690
            End
            Begin VB.Label LblTipoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   270
               Left            =   1575
               TabIndex        =   140
               Tag             =   "6"
               Top             =   3120
               Width           =   2145
            End
            Begin VB.Label LblTipo 
               AutoSize        =   -1  'True
               Caption         =   "Tipo/Limite :"
               Height          =   210
               Left            =   120
               TabIndex        =   138
               Top             =   3120
               Width           =   840
            End
            Begin VB.Label LblRendas 
               AutoSize        =   -1  'True
               Caption         =   "Rendas :"
               Height          =   210
               Left            =   120
               TabIndex        =   136
               Top             =   2820
               Width           =   645
            End
            Begin VB.Label LblSomaRendas 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   270
               Left            =   1200
               TabIndex        =   137
               Tag             =   "6"
               Top             =   2820
               Width           =   1455
            End
         End
         Begin VB.Frame FraRefBanco 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   -74850
            TabIndex        =   102
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.TextBox TxtSerasa 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   15.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   420
               Left            =   7920
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   162
               Tag             =   "5"
               Top             =   1260
               Width           =   2145
            End
            Begin VB.TextBox TxtBanco2 
               Height          =   285
               Left            =   120
               MaxLength       =   10
               TabIndex        =   116
               Tag             =   "5"
               Top             =   2130
               Width           =   1275
            End
            Begin VB.TextBox TxtAgencia2 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1560
               MaxLength       =   7
               TabIndex        =   118
               Tag             =   "5"
               Top             =   2130
               Width           =   615
            End
            Begin VB.TextBox TxtConta2 
               Height          =   285
               Left            =   2400
               MaxLength       =   9
               TabIndex        =   120
               Tag             =   "5"
               Top             =   2130
               Width           =   1035
            End
            Begin VB.TextBox TxtDataAber2 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3600
               MaxLength       =   10
               TabIndex        =   122
               Tag             =   "5"
               Top             =   2130
               Width           =   1035
            End
            Begin VB.TextBox TxtBanco1 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   120
               MaxLength       =   10
               TabIndex        =   104
               Tag             =   "5"
               Top             =   1320
               Width           =   1275
            End
            Begin VB.TextBox TxtAgencia1 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1560
               MaxLength       =   7
               TabIndex        =   106
               Tag             =   "5"
               Top             =   1350
               Width           =   615
            End
            Begin VB.TextBox TxtConta1 
               Height          =   285
               Left            =   2370
               MaxLength       =   9
               TabIndex        =   108
               Tag             =   "5"
               Top             =   1350
               Width           =   1035
            End
            Begin VB.TextBox TxtDataAber1 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3570
               MaxLength       =   10
               TabIndex        =   110
               Tag             =   "5"
               Top             =   1350
               Width           =   1035
            End
            Begin VB.Frame FraCtaConj1 
               Caption         =   "Conta Conjunta"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   555
               Left            =   4830
               TabIndex        =   111
               Top             =   1080
               Width           =   2055
               Begin VB.TextBox TxtCtaConj1 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   330
                  MaxLength       =   1
                  TabIndex        =   112
                  Tag             =   "5"
                  Top             =   210
                  Width           =   345
               End
               Begin VB.Label Label13 
                  AutoSize        =   -1  'True
                  Caption         =   "(S)im"
                  Height          =   210
                  Left            =   780
                  TabIndex        =   113
                  Top             =   210
                  Width           =   375
               End
               Begin VB.Label Label12 
                  AutoSize        =   -1  'True
                  Caption         =   "(N)ão"
                  Height          =   210
                  Left            =   1530
                  TabIndex        =   114
                  Top             =   210
                  Width           =   405
               End
            End
            Begin VB.Frame FraCtaConj2 
               Caption         =   "Conta Conjunta"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   555
               Left            =   4830
               TabIndex        =   123
               Top             =   1860
               Width           =   2055
               Begin VB.TextBox TxtCtaConj2 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   330
                  MaxLength       =   1
                  TabIndex        =   124
                  Tag             =   "5"
                  Top             =   210
                  Width           =   345
               End
               Begin VB.Label Label15 
                  AutoSize        =   -1  'True
                  Caption         =   "(S)im"
                  Height          =   210
                  Left            =   780
                  TabIndex        =   125
                  Top             =   210
                  Width           =   375
               End
               Begin VB.Label Label14 
                  AutoSize        =   -1  'True
                  Caption         =   "(N)ão"
                  Height          =   210
                  Left            =   1530
                  TabIndex        =   126
                  Top             =   210
                  Width           =   405
               End
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               Caption         =   "Ultima consulta ok do Serasa"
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
               Height          =   210
               Left            =   7920
               TabIndex        =   163
               Top             =   1020
               Width           =   2385
            End
            Begin VB.Label LblBanco2 
               AutoSize        =   -1  'True
               Caption         =   "Banco:"
               Height          =   210
               Left            =   120
               TabIndex        =   115
               Top             =   1920
               Width           =   510
            End
            Begin VB.Label LblAgencia2 
               AutoSize        =   -1  'True
               Caption         =   "Agência:"
               Height          =   210
               Left            =   1530
               TabIndex        =   117
               Top             =   1920
               Width           =   645
            End
            Begin VB.Label LblConta2 
               AutoSize        =   -1  'True
               Caption         =   "Conta:"
               Height          =   210
               Left            =   2400
               TabIndex        =   119
               Top             =   1950
               Width           =   465
            End
            Begin VB.Label LblDataAber2 
               AutoSize        =   -1  'True
               Caption         =   "Abertura :"
               Height          =   210
               Left            =   3570
               TabIndex        =   121
               Top             =   1920
               Width           =   735
            End
            Begin VB.Label LblBanco1 
               AutoSize        =   -1  'True
               Caption         =   "Banco:"
               Height          =   210
               Left            =   120
               TabIndex        =   103
               Top             =   1140
               Width           =   510
            End
            Begin VB.Label LblAgencia1 
               AutoSize        =   -1  'True
               Caption         =   "Agência:"
               Height          =   210
               Left            =   1560
               TabIndex        =   105
               Top             =   1170
               Width           =   645
            End
            Begin VB.Label LblConta1 
               AutoSize        =   -1  'True
               Caption         =   "Conta:"
               Height          =   210
               Left            =   2370
               TabIndex        =   107
               Top             =   1170
               Width           =   465
            End
            Begin VB.Label LblDataAber1 
               AutoSize        =   -1  'True
               Caption         =   "Abertura :"
               Height          =   210
               Left            =   3570
               TabIndex        =   109
               Top             =   1170
               Width           =   735
            End
         End
         Begin VB.Frame FraConjuge 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   150
            TabIndex        =   77
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.TextBox TxtCartaoConjuge 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   79
               Tag             =   "3"
               Top             =   720
               Width           =   345
            End
            Begin VB.ComboBox TxtProfissaoConjuge 
               Height          =   330
               Left            =   1200
               Sorted          =   -1  'True
               TabIndex        =   90
               Tag             =   "3"
               Top             =   2670
               Width           =   9465
            End
            Begin VB.TextBox TxtNascConjuge 
               Height          =   285
               Left            =   1200
               MaxLength       =   10
               TabIndex        =   88
               Tag             =   "3"
               Top             =   2370
               Width           =   1155
            End
            Begin VB.TextBox TxtCgcCpfConjuge 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   14
               TabIndex        =   84
               Tag             =   "3"
               Top             =   1770
               Width           =   1700
            End
            Begin VB.TextBox TxtRGConjuge 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   17
               TabIndex        =   86
               Tag             =   "3"
               Top             =   2070
               Width           =   1935
            End
            Begin VB.TextBox TxtNomeConjuge 
               Height          =   285
               Left            =   1200
               MaxLength       =   30
               TabIndex        =   82
               Tag             =   "3"
               Top             =   1470
               Width           =   3735
            End
            Begin VB.TextBox TxtSalarioConjuge 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1200
               MaxLength       =   16
               TabIndex        =   92
               Tag             =   "3"
               Top             =   3000
               Width           =   1815
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "(S)im  ou  (N)ão"
               Height          =   210
               Left            =   2040
               TabIndex        =   80
               Top             =   750
               Width           =   1140
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "&Cartão Adicional :"
               Height          =   210
               Left            =   120
               TabIndex        =   78
               Top             =   750
               WhatsThisHelpID =   640
               Width           =   1275
            End
            Begin VB.Label LblProfissaoConjuge 
               AutoSize        =   -1  'True
               Caption         =   "Profissão :"
               Height          =   210
               Left            =   120
               TabIndex        =   89
               Top             =   2670
               UseMnemonic     =   0   'False
               Width           =   780
            End
            Begin VB.Label LblNascConjuge 
               AutoSize        =   -1  'True
               Caption         =   "Nascto :"
               Height          =   210
               Left            =   120
               TabIndex        =   87
               Top             =   2370
               Width           =   600
            End
            Begin VB.Label LblCgcCpfConjuge 
               AutoSize        =   -1  'True
               Caption         =   "&CPF :"
               Height          =   210
               Left            =   120
               TabIndex        =   83
               Top             =   1770
               Width           =   375
            End
            Begin VB.Label LblRGConjuge 
               AutoSize        =   -1  'True
               Caption         =   "RG :"
               Height          =   210
               Left            =   120
               TabIndex        =   85
               Top             =   2070
               Width           =   315
            End
            Begin VB.Label LblNomeConjuge 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   210
               Left            =   120
               TabIndex        =   81
               Top             =   1470
               WhatsThisHelpID =   640
               Width           =   495
            End
            Begin VB.Label LblSalarioConjuge 
               AutoSize        =   -1  'True
               Caption         =   "Salário :"
               Height          =   210
               Left            =   120
               TabIndex        =   91
               Top             =   3000
               Width           =   585
            End
         End
         Begin VB.Frame FraOutrasRendas 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   -74850
            TabIndex        =   72
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.TextBox TxtVlrORendas 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1300
               MaxLength       =   16
               TabIndex        =   76
               Tag             =   "2"
               Top             =   1860
               Width           =   1875
            End
            Begin VB.TextBox TxtOutrasRendas 
               Height          =   315
               Left            =   1300
               MaxLength       =   30
               TabIndex        =   74
               Tag             =   "2"
               Top             =   1560
               Width           =   3315
            End
            Begin VB.Label LblVlrORendas 
               AutoSize        =   -1  'True
               Caption         =   "Valor :"
               Height          =   210
               Left            =   120
               TabIndex        =   75
               Top             =   1860
               Width           =   480
            End
            Begin VB.Label LblOutrasRendas 
               AutoSize        =   -1  'True
               Caption         =   "Discriminação :"
               Height          =   210
               Left            =   120
               TabIndex        =   73
               Top             =   1560
               Width           =   1095
            End
         End
         Begin VB.Frame FraProfissional 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   -74850
            TabIndex        =   50
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.ComboBox TxtProfissao 
               Height          =   330
               Left            =   1200
               Sorted          =   -1  'True
               TabIndex        =   52
               Tag             =   "1"
               Top             =   210
               Width           =   9465
            End
            Begin VB.TextBox TxtBairroEmpresa 
               Height          =   285
               Left            =   1200
               MaxLength       =   40
               TabIndex        =   65
               Tag             =   "1"
               Top             =   2040
               Width           =   4640
            End
            Begin VB.TextBox TxtNumeroEmpresa 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   6
               TabIndex        =   63
               Tag             =   "1"
               Top             =   1740
               Width           =   705
            End
            Begin VB.TextBox TxtEnderecoEmpresa 
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   61
               Tag             =   "1"
               Top             =   1440
               Width           =   5800
            End
            Begin VB.TextBox TxtCepEmpresa 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   8
               TabIndex        =   58
               Tag             =   "1"
               Top             =   1140
               Width           =   945
            End
            Begin VB.TextBox TxtEmpresa 
               Height          =   285
               Left            =   1200
               MaxLength       =   30
               TabIndex        =   54
               Tag             =   "1"
               Top             =   540
               Width           =   3315
            End
            Begin VB.TextBox TxtFoneComl 
               Height          =   285
               Left            =   1200
               MaxLength       =   14
               TabIndex        =   67
               Tag             =   "1"
               Top             =   2340
               Width           =   1275
            End
            Begin VB.TextBox TxtAdmissao 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   10
               TabIndex        =   56
               Tag             =   "1"
               Top             =   840
               Width           =   1095
            End
            Begin VB.TextBox TxtSalario 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1200
               MaxLength       =   16
               TabIndex        =   71
               Tag             =   "1"
               Top             =   2940
               Width           =   1875
            End
            Begin VB.TextBox TxtCargo 
               Height          =   285
               Left            =   1200
               MaxLength       =   15
               TabIndex        =   69
               Tag             =   "1"
               Top             =   2640
               Width           =   2175
            End
            Begin VB.Label LblBairroEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Bairro :"
               Height          =   210
               Left            =   120
               TabIndex        =   64
               Top             =   2040
               Width           =   525
            End
            Begin VB.Label LblNumeroEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Número :"
               Height          =   210
               Left            =   120
               TabIndex        =   62
               Top             =   1740
               Width           =   645
            End
            Begin VB.Label LblEnderecoEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Endereço :"
               Height          =   210
               Left            =   120
               TabIndex        =   60
               Top             =   1440
               Width           =   780
            End
            Begin VB.Label LblCepEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2190
               TabIndex        =   59
               Tag             =   "1"
               Top             =   1140
               Width           =   5895
            End
            Begin VB.Label LblCepEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "&Cep :"
               Height          =   210
               Left            =   120
               TabIndex        =   57
               Top             =   1140
               Width           =   375
            End
            Begin VB.Label LblEmpresa 
               AutoSize        =   -1  'True
               Caption         =   "Empresa :"
               Height          =   210
               Left            =   120
               TabIndex        =   53
               Top             =   540
               Width           =   720
            End
            Begin VB.Label LblFoneComl 
               AutoSize        =   -1  'True
               Caption         =   "Fone :"
               Height          =   210
               Left            =   120
               TabIndex        =   66
               Top             =   2340
               Width           =   450
            End
            Begin VB.Label LblAdmissao 
               AutoSize        =   -1  'True
               Caption         =   "Admissão :"
               Height          =   210
               Left            =   120
               TabIndex        =   55
               Top             =   840
               Width           =   810
            End
            Begin VB.Label LblCargo 
               AutoSize        =   -1  'True
               Caption         =   "Cargo :"
               Height          =   210
               Left            =   120
               TabIndex        =   68
               Top             =   2640
               Width           =   525
            End
            Begin VB.Label LblSalario 
               AutoSize        =   -1  'True
               Caption         =   "Salário :"
               Height          =   210
               Left            =   120
               TabIndex        =   70
               Top             =   2940
               Width           =   585
            End
            Begin VB.Label LblProfissao 
               AutoSize        =   -1  'True
               Caption         =   "Profissão :"
               Height          =   210
               Left            =   120
               TabIndex        =   51
               Top             =   240
               Width           =   780
            End
         End
         Begin VB.Frame FramPessoal 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   -74880
            TabIndex        =   2
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.TextBox TxtAtivo 
               Alignment       =   2  'Center
               ForeColor       =   &H000000FF&
               Height          =   285
               Left            =   10200
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   153
               Tag             =   "0"
               ToolTipText     =   "Somente Dba e Administrador poderá Alterar"
               Top             =   900
               Width           =   300
            End
            Begin VB.TextBox TxtTransito 
               Alignment       =   2  'Center
               ForeColor       =   &H000000FF&
               Height          =   285
               Left            =   10200
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   151
               Tag             =   "0"
               Top             =   1230
               Width           =   300
            End
            Begin VB.TextBox TxtObservacao 
               Height          =   1065
               Left            =   120
               MaxLength       =   1000
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   43
               Tag             =   "0"
               Top             =   2640
               Width           =   10635
            End
            Begin VB.TextBox TxtComplemento 
               Height          =   285
               Left            =   1200
               MaxLength       =   15
               TabIndex        =   19
               Tag             =   "0"
               Top             =   1440
               Width           =   2415
            End
            Begin VB.TextBox TxtDependentes 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1290
               MaxLength       =   2
               TabIndex        =   45
               Tag             =   "0"
               Top             =   3700
               Width           =   345
            End
            Begin VB.TextBox TxtBairro 
               Height          =   285
               Left            =   2580
               MaxLength       =   40
               TabIndex        =   17
               Tag             =   "0"
               Top             =   1140
               Width           =   4665
            End
            Begin VB.TextBox TxtNumero 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   6
               TabIndex        =   15
               Tag             =   "0"
               Top             =   1140
               Width           =   696
            End
            Begin VB.TextBox TxtEndereco 
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   13
               Tag             =   "0"
               Top             =   840
               Width           =   6045
            End
            Begin VB.TextBox TxtCep 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1200
               MaxLength       =   8
               TabIndex        =   10
               Tag             =   "0"
               Top             =   540
               Width           =   945
            End
            Begin VB.TextBox TxtMae 
               Height          =   285
               Left            =   7350
               MaxLength       =   30
               TabIndex        =   49
               Tag             =   "0"
               Top             =   3700
               Width           =   3435
            End
            Begin VB.TextBox TxtPai 
               Height          =   285
               Left            =   3060
               MaxLength       =   30
               TabIndex        =   47
               Tag             =   "0"
               Top             =   3700
               Width           =   3435
            End
            Begin VB.TextBox TxtNascimento 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   9510
               MaxLength       =   10
               TabIndex        =   27
               Tag             =   "0"
               Top             =   1740
               Width           =   1155
            End
            Begin VB.TextBox TxtCgcCpf 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2550
               MaxLength       =   14
               TabIndex        =   6
               Tag             =   "0"
               Top             =   240
               Width           =   1700
            End
            Begin VB.TextBox TxtLoja 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   4050
               MaxLength       =   2
               TabIndex        =   23
               Tag             =   "0"
               Top             =   1740
               Width           =   375
            End
            Begin VB.TextBox TxtFone 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5340
               MaxLength       =   15
               TabIndex        =   25
               Tag             =   "0"
               Top             =   1740
               Width           =   1935
            End
            Begin VB.TextBox TxtCartao 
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
               Left            =   1200
               MaxLength       =   7
               TabIndex        =   4
               Tag             =   "0"
               Top             =   240
               Width           =   900
            End
            Begin VB.TextBox TxtRG 
               Height          =   285
               Left            =   1200
               MaxLength       =   17
               TabIndex        =   21
               Tag             =   "0"
               Top             =   1740
               Width           =   1935
            End
            Begin VB.TextBox TxtNome 
               Height          =   285
               Left            =   4980
               MaxLength       =   40
               TabIndex        =   8
               Tag             =   "0"
               Top             =   240
               Width           =   4995
            End
            Begin VB.Frame FraEstadoCivil 
               Caption         =   "Estado Civil"
               Height          =   555
               Left            =   3780
               TabIndex        =   32
               Top             =   2070
               Width           =   4935
               Begin VB.TextBox TxtEstadoCivil 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   390
                  MaxLength       =   1
                  TabIndex        =   33
                  Tag             =   "0"
                  Top             =   210
                  Width           =   345
               End
               Begin VB.Label Label7 
                  AutoSize        =   -1  'True
                  Caption         =   "(O)utros"
                  Height          =   210
                  Left            =   4080
                  TabIndex        =   38
                  Top             =   210
                  Width           =   615
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "(D)ivorciado"
                  Height          =   210
                  Left            =   3060
                  TabIndex        =   37
                  Top             =   210
                  Width           =   885
               End
               Begin VB.Label Label5 
                  AutoSize        =   -1  'True
                  Caption         =   "(V)iúvo"
                  Height          =   210
                  Left            =   2460
                  TabIndex        =   36
                  Top             =   210
                  Width           =   540
               End
               Begin VB.Label Label4 
                  AutoSize        =   -1  'True
                  Caption         =   "(S)olteiro"
                  Height          =   210
                  Left            =   1710
                  TabIndex        =   35
                  Top             =   210
                  Width           =   660
               End
               Begin VB.Label Label3 
                  AutoSize        =   -1  'True
                  Caption         =   "(C)asado"
                  Height          =   210
                  Left            =   960
                  TabIndex        =   34
                  Top             =   210
                  Width           =   675
               End
            End
            Begin VB.Frame FraCasaPropria 
               Caption         =   "Casa Própria"
               Height          =   555
               Left            =   8820
               TabIndex        =   39
               Top             =   2070
               Width           =   1875
               Begin VB.TextBox TxtCasaPropria 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   480
                  MaxLength       =   1
                  TabIndex        =   40
                  Tag             =   "0"
                  Top             =   210
                  Width           =   345
               End
               Begin VB.Label Label9 
                  AutoSize        =   -1  'True
                  Caption         =   "(S)im"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   178
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   210
                  Left            =   930
                  TabIndex        =   41
                  Top             =   210
                  Width           =   375
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "(N)ão"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   178
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   210
                  Left            =   1350
                  TabIndex        =   42
                  Top             =   210
                  Width           =   375
               End
            End
            Begin VB.Frame FraSexo 
               Caption         =   "Sexo"
               Height          =   555
               Left            =   1200
               TabIndex        =   28
               Top             =   2070
               Width           =   2535
               Begin VB.TextBox TxtSexo 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   285
                  Left            =   180
                  MaxLength       =   1
                  TabIndex        =   29
                  Tag             =   "0"
                  Top             =   210
                  Width           =   345
               End
               Begin VB.Label Label2 
                  AutoSize        =   -1  'True
                  Caption         =   "(F)eminino"
                  Height          =   210
                  Left            =   1650
                  TabIndex        =   31
                  Top             =   210
                  Width           =   750
               End
               Begin VB.Label Label1 
                  AutoSize        =   -1  'True
                  Caption         =   "(M)asculino"
                  Height          =   210
                  Left            =   630
                  TabIndex        =   30
                  Top             =   210
                  Width           =   840
               End
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "Cartão Ativo:"
               ForeColor       =   &H00000080&
               Height          =   210
               Left            =   8460
               TabIndex        =   154
               Top             =   900
               WhatsThisHelpID =   640
               Width           =   945
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               Caption         =   "Cartão em Transito:"
               ForeColor       =   &H00000080&
               Height          =   210
               Left            =   8460
               TabIndex        =   152
               Top             =   1230
               WhatsThisHelpID =   640
               Width           =   1410
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "&Complemento :"
               Height          =   210
               Left            =   120
               TabIndex        =   18
               Top             =   1440
               Width           =   1050
            End
            Begin VB.Label LblDependentes 
               AutoSize        =   -1  'True
               Caption         =   "Dependentes:"
               Height          =   210
               Left            =   210
               TabIndex        =   44
               Top             =   3700
               Width           =   1005
            End
            Begin VB.Label LblBairro 
               AutoSize        =   -1  'True
               Caption         =   "&Bairro :"
               Height          =   210
               Left            =   1980
               TabIndex        =   16
               Top             =   1140
               Width           =   525
            End
            Begin VB.Label LblNumero 
               AutoSize        =   -1  'True
               Caption         =   "&Número :"
               Height          =   210
               Left            =   120
               TabIndex        =   14
               Top             =   1140
               Width           =   645
            End
            Begin VB.Label LblEndereco 
               AutoSize        =   -1  'True
               Caption         =   "&Endereço :"
               Height          =   210
               Left            =   120
               TabIndex        =   12
               Top             =   840
               Width           =   780
            End
            Begin VB.Label LblCepDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2190
               TabIndex        =   11
               Tag             =   "0"
               Top             =   540
               Width           =   5895
            End
            Begin VB.Label LblCep 
               AutoSize        =   -1  'True
               Caption         =   "&Cep :"
               Height          =   210
               Left            =   120
               TabIndex        =   9
               Top             =   540
               Width           =   375
            End
            Begin VB.Label LblMae 
               AutoSize        =   -1  'True
               Caption         =   "Mãe:"
               Height          =   210
               Left            =   6930
               TabIndex        =   48
               Top             =   3700
               Width           =   345
            End
            Begin VB.Label LblPai 
               Caption         =   "Pai:"
               Height          =   195
               Left            =   2580
               TabIndex        =   46
               Top             =   3700
               Width           =   435
            End
            Begin VB.Label LblNascimento 
               AutoSize        =   -1  'True
               Caption         =   "Nascimento:"
               Height          =   210
               Left            =   8430
               TabIndex        =   26
               Top             =   1740
               Width           =   885
            End
            Begin VB.Label LblCGCCPF 
               AutoSize        =   -1  'True
               Caption         =   "&CPF:"
               Height          =   210
               Left            =   2150
               TabIndex        =   5
               Top             =   240
               Width           =   330
            End
            Begin VB.Label LblLoja 
               AutoSize        =   -1  'True
               Caption         =   "&Loja:"
               Height          =   210
               Left            =   3600
               TabIndex        =   22
               Top             =   1740
               Width           =   345
            End
            Begin VB.Label LblCartao 
               AutoSize        =   -1  'True
               Caption         =   "Cartão:"
               Height          =   210
               Left            =   120
               TabIndex        =   3
               Top             =   240
               Width           =   525
            End
            Begin VB.Label LblRG 
               AutoSize        =   -1  'True
               Caption         =   "RG :"
               Height          =   210
               Left            =   120
               TabIndex        =   20
               Top             =   1740
               Width           =   315
            End
            Begin VB.Label LblFone 
               AutoSize        =   -1  'True
               Caption         =   "&Fone:"
               Height          =   210
               Left            =   4830
               TabIndex        =   24
               Top             =   1740
               WhatsThisHelpID =   640
               Width           =   405
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome:"
               Height          =   210
               Left            =   4410
               TabIndex        =   7
               Top             =   240
               WhatsThisHelpID =   640
               Width           =   450
            End
         End
         Begin VB.Frame FraRefComl 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4155
            Left            =   -74850
            TabIndex        =   93
            Tag             =   "TabSize"
            Top             =   300
            Width           =   10875
            Begin VB.TextBox TxtRefComlFone1 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5220
               MaxLength       =   14
               TabIndex        =   97
               Tag             =   "4"
               Top             =   1230
               Width           =   1275
            End
            Begin VB.TextBox TxtRefComlNome1 
               Height          =   285
               Left            =   1200
               MaxLength       =   30
               TabIndex        =   95
               Tag             =   "4"
               Top             =   1230
               Width           =   3315
            End
            Begin VB.TextBox TxtRefComlFone2 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5220
               MaxLength       =   14
               TabIndex        =   101
               Tag             =   "4"
               Top             =   1530
               Width           =   1275
            End
            Begin VB.TextBox TxtRefComlNome2 
               Height          =   285
               Left            =   1200
               MaxLength       =   30
               TabIndex        =   99
               Tag             =   "4"
               Top             =   1530
               Width           =   3315
            End
            Begin VB.Label LblRefComlFone1 
               AutoSize        =   -1  'True
               Caption         =   "Fone :"
               Height          =   210
               Left            =   4650
               TabIndex        =   96
               Top             =   1230
               Width           =   450
            End
            Begin VB.Label LblRefComlNome1 
               AutoSize        =   -1  'True
               Caption         =   "Nome :"
               Height          =   210
               Left            =   120
               TabIndex        =   94
               Top             =   1230
               Width           =   495
            End
            Begin VB.Label LblRefComlFone2 
               AutoSize        =   -1  'True
               Caption         =   "Fone :"
               Height          =   210
               Left            =   4650
               TabIndex        =   100
               Top             =   1530
               Width           =   450
            End
            Begin VB.Label LblRefComlNome2 
               AutoSize        =   -1  'True
               Caption         =   "Nome :"
               Height          =   210
               Left            =   120
               TabIndex        =   98
               Top             =   1530
               Width           =   495
            End
         End
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         Caption         =   "CARTAO:CLIENTE :CPF"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   285
         Left            =   120
         TabIndex        =   165
         Top             =   4830
         Width           =   10500
      End
   End
End
Attribute VB_Name = "FrmCadCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCadCliente As Recordset
Dim TblCadClienteAux As Recordset
Dim Cartao As String
Dim DeuErro As Boolean
Dim NumErro As String
Dim ClienteNc As String
Dim Dba As Boolean
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    TabNavegacao.Tab = 0
    Screen.MousePointer = vbHourglass
    Screen.MousePointer = 0
    If Mid(Transfer, 8) = "NADA CONSTA" Then
        '****************************************************************************************************************************
        SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + "CADCLIENTE" + AspTip + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Usuario = " + AspTip + Usuariooracle + AspTip + Chr(13)
        Set TblConsOk = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsOk.EOF) Then
           Ativa_Botao
           If Mid(TblConsOk("BotaoAcesso"), 3, 1) = "X" Then
                Set TblConsOk = Nothing
                Opcao = "A"
                Desativa_Botao
                Gravar.Caption = "&Alterar"
            Else
                Set TblConsOk = Nothing
                Opcao = "V"
                Desativa_Botao
                Gravar.Caption = "&OK"
            End If
        End If
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao = Left(Transfer, 7)
        Me.Show
        DoEvents
        TxtCartao.SetFocus
        ClienteNc = TxtCartao
    Else
        ClienteNc = ""
        Me.Show
        Ativa_Botao
        'ConverteIntegrado
        'TestarCgcCpf
        'AjustarCgcCpf
    End If
    '****************************************************************************************************************************
    ReSizePosition Me
    '****************************************************************************************************************************
    Call Padrao_Profissao(TxtProfissao, Me)
    Call Padrao_Profissao(TxtProfissaoConjuge, Me)
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(Usuariooracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Dba = True
    If InStr(Nome, "(ADM)") <> 0 Then Dba = True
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
'*******************************************************************************************************************************
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
End Sub
'*******************************************************************************************************************************
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '********************************************* NOVO BOTAO *******************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + AspTip + "CADCLIENTE" + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + "10" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuBotao WHERE Programa= " + AspTip + "CADCLIENTE" + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO CADCLIENTE ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + AspTip + "CADCLIENTE" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Dim Botao(20)
        Botao(1) = "Inclusão"
        Botao(2) = "Exclusão"
        Botao(3) = "Alteração"
        Botao(4) = "Verificar"
        Botao(5) = "Consultar"
        Botao(6) = "Grid de Consulta"
        Botao(7) = "Listagens"
        Botao(8) = "Alt.Limite"
        Botao(9) = "Ativar Cartão"
        Botao(10) = "Transito Final"
        For A = 1 To 10
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + AspTip + "CADCLIENTE" + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + AspTip + MascRet + AspTip + ", " + Chr(13)
            SQL = SQL + AspTip + Botao(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left("XXXXXXXXXX" + Space(20), 20) + AspTip
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + "CADCLIENTE" + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + "CADCLIENTE" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + AspTip + Usuariooracle + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(10).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    TlbOpcoes.Buttons(13).Enabled = True
    If Not (TblCons.EOF) Then
        If Mid(TblCons("BotaoAcesso"), 1, 1) <> "X" Then TlbOpcoes.Buttons(1).Visible = False Else TlbOpcoes.Buttons(1).Visible = True
        If Mid(TblCons("BotaoAcesso"), 2, 1) <> "X" Then TlbOpcoes.Buttons(2).Visible = False Else TlbOpcoes.Buttons(2).Visible = True
        If Mid(TblCons("BotaoAcesso"), 3, 1) <> "X" Then TlbOpcoes.Buttons(3).Visible = False Else TlbOpcoes.Buttons(3).Visible = True
        If Mid(TblCons("BotaoAcesso"), 4, 1) <> "X" Then TlbOpcoes.Buttons(4).Visible = False Else TlbOpcoes.Buttons(4).Visible = True
        If Mid(TblCons("BotaoAcesso"), 5, 1) <> "X" Then TlbOpcoes.Buttons(5).Visible = False Else TlbOpcoes.Buttons(5).Visible = True
        If Mid(TblCons("BotaoAcesso"), 6, 1) <> "X" Then TlbOpcoes.Buttons(6).Visible = False Else TlbOpcoes.Buttons(6).Visible = True
        If Mid(TblCons("BotaoAcesso"), 7, 1) <> "X" Then TlbOpcoes.Buttons(7).Visible = False Else TlbOpcoes.Buttons(7).Visible = True
        If Mid(TblCons("BotaoAcesso"), 8, 1) <> "X" Then TlbOpcoes.Buttons(9).Visible = False Else TlbOpcoes.Buttons(8).Visible = True
        If Mid(TblCons("BotaoAcesso"), 9, 1) <> "X" Then TlbOpcoes.Buttons(10).Visible = False Else TlbOpcoes.Buttons(10).Visible = True
        If Mid(TblCons("BotaoAcesso"), 10, 1) <> "X" Then TlbOpcoes.Buttons(11).Visible = False Else TlbOpcoes.Buttons(11).Visible = True
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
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
    OptCartao.Visible = False
    OptNome.Visible = False
    Desativa_Campos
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
    TlbOpcoes.Buttons(10).Enabled = False
    TlbOpcoes.Buttons(11).Enabled = False
    TlbOpcoes.Buttons(13).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtHistorico.Locked = False
    TxtCartao.Enabled = True
    If Opcao = "X" Then
        Exit Sub
    End If
    If Opcao = "T" Then
        Exit Sub
    End If
    If Opcao = "L" Then
        TxtTipo.Enabled = True
        Exit Sub
    End If
    TxtCgcCpf.Enabled = True
    TxtNome.Enabled = True
    TxtAtivo.Enabled = True
    TxtAtivo.Locked = True
    If Dba = True Then
       TxtAtivo.Locked = False
    End If
    TxtTransito.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtBairro.Enabled = True
    TxtComplemento.Enabled = True
    TxtRG.Enabled = True
    TxtLoja.Enabled = True
    TxtFone.Enabled = True
    TxtFoneComl.Enabled = True
    TxtNascimento.Enabled = True
    TxtProfissao.Enabled = True
    TxtSexo.Enabled = True
    TxtEstadoCivil.Enabled = True
    TxtCasaPropria.Enabled = True
    TxtDependentes.Enabled = True
    TxtObservacao.Enabled = True
    TxtPai.Enabled = True
    TxtMae.Enabled = True
    TxtEmpresa.Enabled = True
    TxtAdmissao.Enabled = True
    TxtCepEmpresa.Enabled = True
    TxtEnderecoEmpresa.Enabled = True
    TxtNumeroEmpresa.Enabled = True
    TxtBairroEmpresa.Enabled = True
    TxtCargo.Enabled = True
    TxtSalario.Enabled = True
    TxtOutrasRendas.Enabled = True
    TxtVlrORendas.Enabled = True
    TxtCartaoConjuge.Enabled = True
    TxtNomeConjuge.Enabled = True
    TxtCgcCpfConjuge.Enabled = True
    TxtRGConjuge.Enabled = True
    TxtNascConjuge.Enabled = True
    TxtProfissaoConjuge.Enabled = True
    TxtSalarioConjuge.Enabled = True
    TxtRefComlNome1.Enabled = True
    TxtRefComlFone1.Enabled = True
    TxtRefComlNome2.Enabled = True
    TxtRefComlFone2.Enabled = True
    TxtBanco1.Enabled = True
    TxtCtaConj1.Enabled = True
    TxtAgencia1.Enabled = True
    TxtConta1.Enabled = True
    TxtDataAber1.Enabled = True
    TxtBanco2.Enabled = True
    TxtCtaConj2.Enabled = True
    TxtAgencia2.Enabled = True
    TxtConta2.Enabled = True
    TxtDataAber2.Enabled = True
    TxtHistorico.Enabled = True
    TxtCartaoCom.Enabled = True
    TxtTipo.Enabled = True
    TxtInclusao.Enabled = True
    TxtMotivo.Enabled = True
    TxtMotivoObs.Enabled = True
    If Opcao <> "I" Then
        TxtCgcCpf.Locked = False
        TxtNome.Locked = False
        TxtTipo.Locked = False
        TxtSalario.Locked = False
        TxtSalarioConjuge.Locked = False
        TxtVlrORendas.Locked = False
        TxtTipo.Locked = False
    End If
    If Val(EmpresaFixa) <> 0 And Opcao <> "I" Then
        TxtCgcCpf.Locked = True
        TxtNome.Locked = True
        TxtTipo.Locked = True
        TxtSalario.Locked = True
        TxtSalarioConjuge.Locked = True
        TxtVlrORendas.Locked = True
        TxtTipo.Locked = True
    End If
End Sub
Private Sub Desativa_Campos()
    TxtCartao.Enabled = False
    TxtCgcCpf.Enabled = False
    TxtNome.Enabled = False
    TxtAtivo.Enabled = False
    TxtTransito.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtBairro.Enabled = False
    TxtComplemento.Enabled = False
    TxtRG.Enabled = False
    TxtLoja.Enabled = False
    TxtFone.Enabled = False
    TxtFoneComl.Enabled = False
    TxtNascimento.Enabled = False
    TxtProfissao.Enabled = False
    TxtSexo.Enabled = False
    TxtEstadoCivil.Enabled = False
    TxtCasaPropria.Enabled = False
    TxtDependentes.Enabled = False
    TxtObservacao.Enabled = False
    TxtPai.Enabled = False
    TxtMae.Enabled = False
    TxtEmpresa.Enabled = False
    TxtAdmissao.Enabled = False
    TxtCepEmpresa.Enabled = False
    TxtEnderecoEmpresa.Enabled = False
    TxtNumeroEmpresa.Enabled = False
    TxtBairroEmpresa.Enabled = False
    TxtCargo.Enabled = False
    TxtSalario.Enabled = False
    TxtOutrasRendas.Enabled = False
    TxtVlrORendas.Enabled = False
    TxtCartaoConjuge.Enabled = False
    TxtNomeConjuge.Enabled = False
    TxtCgcCpfConjuge.Enabled = False
    TxtRGConjuge.Enabled = False
    TxtNascConjuge.Enabled = False
    TxtProfissaoConjuge.Enabled = False
    TxtSalarioConjuge.Enabled = False
    TxtRefComlNome1.Enabled = False
    TxtRefComlFone1.Enabled = False
    TxtRefComlNome2.Enabled = False
    TxtRefComlFone2.Enabled = False
    TxtBanco1.Enabled = False
    TxtCtaConj1.Enabled = False
    TxtAgencia1.Enabled = False
    TxtConta1.Enabled = False
    TxtDataAber1.Enabled = False
    TxtBanco2.Enabled = False
    TxtCtaConj2.Enabled = False
    TxtAgencia2.Enabled = False
    TxtConta2.Enabled = False
    TxtDataAber2.Enabled = False
    TxtHistorico.Enabled = False
    TxtCartaoCom.Enabled = False
    TxtTipo.Enabled = False
    TxtInclusao.Enabled = False
    TxtMotivo.Enabled = False
    TxtMotivoObs.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    On Error Resume Next
    SQL = "SELECT * FROM CADCLIENTE WHERE Cartao = " + AspTip + TblCadCliente("Cartao") + AspTip
    Set TblCadClienteAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadClienteAux("Cartao"))) Then TxtCartao = TblCadClienteAux("Cartao") Else TxtCartao = ""
    If Not (IsNull(TblCadClienteAux("Cgccpf"))) Then TxtCgcCpf = TblCadClienteAux("Cgccpf") Else TxtCgcCpf = ""
    If Not (IsNull(TblCadClienteAux("Nome"))) Then TxtNome = TblCadClienteAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadClienteAux("Cep"))) Then TxtCep = TblCadClienteAux("Cep") Else TxtCep = ""
    If Not (IsNull(TblCadClienteAux("Endereco"))) Then TxtEndereco = TblCadClienteAux("Endereco") Else TxtEndereco = ""
    If Not (IsNull(TblCadClienteAux("Numero"))) Then TxtNumero = TblCadClienteAux("Numero") Else TxtNumero = ""
    If Not (IsNull(TblCadClienteAux("Bairro"))) Then TxtBairro = TblCadClienteAux("Bairro") Else TxtBairro = ""
    If Not (IsNull(TblCadClienteAux("Complemento"))) Then TxtComplemento = TblCadClienteAux("Complemento") Else TxtComplemento = ""
    If Not (IsNull(TblCadClienteAux("Rg"))) Then TxtRG = TblCadClienteAux("Rg") Else TxtRG = ""
    If Not (IsNull(TblCadClienteAux("Loja"))) Then MascTip = "##": MascCpo = TblCadClienteAux("Loja"): Mascara: TxtLoja = MascRet
    If Not (IsNull(TblCadClienteAux("Fone"))) Then TxtFone = TblCadClienteAux("Fone") Else TxtFone = ""
    If Not (IsNull(TblCadClienteAux("Fonecoml"))) Then TxtFoneComl = TblCadClienteAux("Fonecoml") Else TxtFoneComl = ""
    If Not (IsNull(TblCadClienteAux("Nascimento"))) Then TxtNascimento = TblCadClienteAux("Nascimento") Else TxtNascimento = ""
    If Not (IsNull(TblCadClienteAux("Profissao"))) Then TxtProfissao = TblCadClienteAux("Profissao") Else TxtProfissao = ""
    If Not (IsNull(TblCadClienteAux("Sexo"))) Then TxtSexo = TblCadClienteAux("Sexo") Else TxtSexo = ""
    If Not (IsNull(TblCadClienteAux("EstadoCivil"))) Then TxtEstadoCivil = TblCadClienteAux("EstadoCivil") Else TxtEstadoCivil = ""
    If Not (IsNull(TblCadClienteAux("CasaPropria"))) Then TxtCasaPropria = TblCadClienteAux("CasaPropria") Else TxtCasaPropria = ""
    If Not (IsNull(TblCadClienteAux("Dependentes"))) Then MascTip = "9#": MascCpo = TblCadClienteAux("Dependentes"): Mascara: TxtDependentes = MascRet
    If Not (IsNull(TblCadClienteAux("Observacao"))) Then TxtObservacao = TblCadClienteAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblCadClienteAux("Pai"))) Then TxtPai = TblCadClienteAux("Pai") Else TxtPai = ""
    If Not (IsNull(TblCadClienteAux("Mae"))) Then TxtMae = TblCadClienteAux("Mae") Else TxtMae = ""
    If Not (IsNull(TblCadClienteAux("Empresa"))) Then TxtEmpresa = TblCadClienteAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblCadClienteAux("Admissao"))) Then TxtAdmissao = TblCadClienteAux("Admissao") Else TxtAdmissao = ""
    If Not (IsNull(TblCadClienteAux("Cepempresa"))) Then TxtCepEmpresa = TblCadClienteAux("Cepempresa") Else TxtCepEmpresa = ""
    If Not (IsNull(TblCadClienteAux("Enderecoempresa"))) Then TxtEnderecoEmpresa = TblCadClienteAux("Enderecoempresa") Else TxtEnderecoEmpresa = ""
    If Not (IsNull(TblCadClienteAux("Numeroempresa"))) Then TxtNumeroEmpresa = TblCadClienteAux("Numeroempresa") Else TxtNumeroEmpresa = ""
    If Not (IsNull(TblCadClienteAux("Bairroempresa"))) Then TxtBairroEmpresa = TblCadClienteAux("Bairroempresa") Else TxtBairroEmpresa = ""
    If Not (IsNull(TblCadClienteAux("Cargo"))) Then TxtCargo = TblCadClienteAux("Cargo") Else TxtCargo = ""
    If Not (IsNull(TblCadClienteAux("Salario"))) Then MascTip = "999999999999#,##": MascCpo = TblCadClienteAux("Salario"): Mascara: TxtSalario = MascRet
    If Not (IsNull(TblCadClienteAux("Outrasrendas"))) Then TxtOutrasRendas = TblCadClienteAux("Outrasrendas") Else TxtOutrasRendas = ""
    If Not (IsNull(TblCadClienteAux("Vlrorendas"))) Then MascTip = "999999999999#,##": MascCpo = TblCadClienteAux("Vlrorendas"): Mascara: TxtVlrORendas = MascRet
    If Not (IsNull(TblCadClienteAux("CartaoConjuge"))) Then TxtCartaoConjuge = TblCadClienteAux("CartaoConjuge") Else TxtCartaoConjuge = ""
    If Not (IsNull(TblCadClienteAux("Nomeconjuge"))) Then TxtNomeConjuge = TblCadClienteAux("Nomeconjuge") Else TxtNomeConjuge = ""
    If Not (IsNull(TblCadClienteAux("Cgccpfconjuge"))) Then TxtCgcCpfConjuge = TblCadClienteAux("Cgccpfconjuge") Else TxtCgcCpfConjuge = ""
    If Not (IsNull(TblCadClienteAux("Rgconjuge"))) Then TxtRGConjuge = TblCadClienteAux("Rgconjuge") Else TxtRGConjuge = ""
    If Not (IsNull(TblCadClienteAux("Nascconjuge"))) Then TxtNascConjuge = TblCadClienteAux("Nascconjuge") Else TxtNascConjuge = ""
    If Not (IsNull(TblCadClienteAux("Profissaoconjuge"))) Then TxtProfissaoConjuge = TblCadClienteAux("Profissaoconjuge") Else TxtProfissaoConjuge = ""
    If Not (IsNull(TblCadClienteAux("Salarioconjuge"))) Then MascTip = "999999999999#,##": MascCpo = TblCadClienteAux("Salarioconjuge"): Mascara: TxtSalarioConjuge = MascRet
    If Not (IsNull(TblCadClienteAux("Refcomlnome1"))) Then TxtRefComlNome1 = TblCadClienteAux("Refcomlnome1") Else TxtRefComlNome1 = ""
    If Not (IsNull(TblCadClienteAux("Refcomlfone1"))) Then TxtRefComlFone1 = TblCadClienteAux("Refcomlfone1") Else TxtRefComlFone1 = ""
    If Not (IsNull(TblCadClienteAux("Refcomlnome2"))) Then TxtRefComlNome2 = TblCadClienteAux("Refcomlnome2") Else TxtRefComlNome2 = ""
    If Not (IsNull(TblCadClienteAux("Refcomlfone2"))) Then TxtRefComlFone2 = TblCadClienteAux("Refcomlfone2") Else TxtRefComlFone2 = ""
    If Not (IsNull(TblCadClienteAux("Banco1"))) Then TxtBanco1 = TblCadClienteAux("Banco1") Else TxtBanco1 = ""
    If Not (IsNull(TblCadClienteAux("CtaConj1"))) Then TxtCtaConj1 = TblCadClienteAux("CtaConj1") Else TxtCtaConj1 = ""
    If Not (IsNull(TblCadClienteAux("Agencia1"))) Then TxtAgencia1 = TblCadClienteAux("Agencia1") Else TxtAgencia1 = ""
    If Not (IsNull(TblCadClienteAux("Conta1"))) Then TxtConta1 = TblCadClienteAux("Conta1") Else TxtConta1 = ""
    If Not (IsNull(TblCadClienteAux("Serasa"))) Then TxtSerasa = TblCadClienteAux("Serasa") Else TxtSerasa = ""
    If Not (IsNull(TblCadClienteAux("Dataaber1"))) Then TxtDataAber1 = TblCadClienteAux("Dataaber1") Else TxtDataAber1 = ""
    If Not (IsNull(TblCadClienteAux("Banco2"))) Then TxtBanco2 = TblCadClienteAux("Banco2") Else TxtBanco2 = ""
    If Not (IsNull(TblCadClienteAux("CtaConj2"))) Then TxtCtaConj2 = TblCadClienteAux("CtaConj2") Else TxtCtaConj2 = ""
    If Not (IsNull(TblCadClienteAux("Agencia2"))) Then TxtAgencia2 = TblCadClienteAux("Agencia2") Else TxtAgencia2 = ""
    If Not (IsNull(TblCadClienteAux("Conta2"))) Then TxtConta2 = TblCadClienteAux("Conta2") Else TxtConta2 = ""
    If Not (IsNull(TblCadClienteAux("Dataaber2"))) Then TxtDataAber2 = TblCadClienteAux("Dataaber2") Else TxtDataAber2 = ""
    If Not (IsNull(TblCadClienteAux("Historico"))) Then TxtHistorico = TblCadClienteAux("Historico") Else TxtHistorico = ""
    If Not (IsNull(TblCadClienteAux("CartaoCom"))) Then TxtCartaoCom = TblCadClienteAux("CartaoCom") Else TxtCartaoCom = ""
    If Not (IsNull(TblCadClienteAux("Tipo"))) Then TxtTipo = TblCadClienteAux("Tipo") Else TxtTipo = ""
    If Not (IsNull(TblCadClienteAux("Inclusao"))) Then TxtInclusao = TblCadClienteAux("Inclusao") Else TxtInclusao = ""
    If Not (IsNull(TblCadClienteAux("CartaoTransito"))) Then TxtTransito = TblCadClienteAux("CartaoTransito") Else TxtTransito = ""
    If Not (IsNull(TblCadClienteAux("CartaoAtivo"))) Then TxtAtivo = TblCadClienteAux("CartaoAtivo") Else TxtAtivo = ""
    If Not (IsNull(TblCadClienteAux("Motivo"))) Then TxtMotivo = TblCadClienteAux("Motivo") Else TxtMotivo = ""
    If Not (IsNull(TblCadClienteAux("MotivoObs"))) Then TxtMotivoObs = TblCadClienteAux("MotivoObs") Else TxtMotivoObs = ""
    DescricaoMotivo
    DescricaoCep
    DescricaoCepempresa
    DescricaoTipo
    Rendas
    Cartao = TxtCartao
    LblNavegacao = "Cartão:" + TxtCartao + " - " + TxtNome + " Cnpj/Cpf : " + TxtCgcCpf
    SQL = "SELECT Count(*) FROM CobDoc" + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " CNPJCPF = " + AspTip + TxtCgcCpf + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtCgcCpf.Enabled = True
    If TblCons(0) <> 0 Then
        TxtCgcCpf.Enabled = False
    End If
    Set TblCons = Nothing
    If Val(EmpresaFixa) <> 0 And Opcao <> "I" Then
        If TxtNome = "INCLUIDO DIRETAMENTE PELO SISTEMA" Then
            TxtNome.Locked = False
            TxtTipo.Locked = False
            TxtSalario.Locked = False
            TxtSalarioConjuge.Locked = False
            TxtVlrORendas.Locked = False
        Else
            TxtNome.Locked = True
            TxtTipo.Locked = True
            TxtTransito.Locked = True
            TxtSalario.Locked = True
            TxtSalarioConjuge.Locked = True
            TxtVlrORendas.Locked = True
        End If
    End If
    If Val(EmpresaFixa) = 0 Then
        TxtNome.Locked = False
        TxtTipo.Locked = False
         TxtSalario.Locked = False
        TxtSalarioConjuge.Locked = False
        TxtVlrORendas.Locked = False
    End If
    CarregaListaLimite
End Sub
Private Sub CarregaListaLimite()
    ListaLimite.Clear
    SQL = "SELECT * FROM Ocor_CadClienteLim WHERE Cartao = " + MSqlStr(TxtCartao) + " ORDER BY Data,Hora"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    While Not (TblCons.EOF)
        SQL = "SELECT Limite FROM CadClienteTipo WHERE Codigo = " + AspTip + TblCons("TipoAnt") + AspTip
        Set TblConsLim = AbreTabela.SqlSELECT(SQL)
        MascTip = "999.99#,##": MascCpo = TblConsLim("Limite"): Mascara: LimAnt = MascRet
        Set TblConsLim = Nothing
        '************************************************************************************************************************
        SQL = "SELECT Limite FROM CadClienteTipo WHERE Codigo = " + AspTip + TblCons("TipoAtu") + AspTip
        Set TblConsLim = AbreTabela.SqlSELECT(SQL)
        MascTip = "999.99#,##": MascCpo = TblConsLim("Limite"): Mascara: LimAtu = MascRet
        Set TblConsLim = Nothing
        '************************************************************************************************************************
        ListaLimite.AddItem (Format(TblCons("Data"), "DD/MM/YY") + " " + TblCons("Hora") + " " + Left(TblCons("Usuario") + Space(15), 15) + "[" + TblCons("TipoAnt") + "]" + LimAnt + "[" + TblCons("TipoAtu")) + "]" + LimAtu
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCartao = "" Then Exit Sub
    Botao_Gravar
    'If Opcao = "I" Or Opcao = "A" Then
    'Gravar_Tabela
    'End If
    'If Opcao = "I" Then
    'Opcao = "A"
    'Gravar.Caption = "&Alterar"
    'End If
End Sub
Private Sub Gravar_Tabela()
    Dim Transito As Boolean
    Dim Mult As Boolean
    Transito = False
    If Opcao = "I" Or Opcao = "A" Then
        If TxtAtivo = "" Or Val(EmpresaFixa) = 0 Then
            Msg = MsgBox("Fará um CARTÃO novo para este cliente ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbYes Then Transito = True
        End If
    End If
    If Opcao = "A" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadCliente SET " + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + " UltimaAlteracao = " + MascRetSql
        SQL = SQL + " WHERE Cartao=" + AspTip + Cartao + AspTip
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    If Opcao = "X" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadCliente SET " + Chr(13)
        SQL = SQL + " CartaoAtivo = " + MSqlStr("X") + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + ", UltimaAlteracao = " + MascRetSql
        SQL = SQL + " WHERE Cartao=" + AspTip + Cartao + AspTip
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "T" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadCliente SET " + Chr(13)
        SQL = SQL + " CartaoTransito = Null " + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + ", UltimaAlteracao = " + MascRetSql
        SQL = SQL + " WHERE Cartao=" + AspTip + Cartao + AspTip
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "DELETE FROM CadCliente WHERE Cartao=" + MSqlStr(TxtCartao)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Screen.MousePointer = 0
        Exit Sub
    End If
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Cartao": CpoTxt(NCpo) = TxtCartao: CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cgccpf": CpoTxt(NCpo) = TxtCgcCpf: CpoMas(NCpo) = "A14"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cep": CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "Endereco": CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "Bairro": CpoTxt(NCpo) = TxtBairro: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = TxtComplemento: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: Cpo(NCpo) = "Rg": CpoTxt(NCpo) = TxtRG: CpoMas(NCpo) = "A17"
    NCpo = NCpo + 1: Cpo(NCpo) = "Loja": CpoTxt(NCpo) = TxtLoja: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fone": CpoTxt(NCpo) = TxtFone: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fonecoml": CpoTxt(NCpo) = TxtFoneComl: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nascimento": CpoTxt(NCpo) = TxtNascimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Profissao": CpoTxt(NCpo) = TxtProfissao: CpoMas(NCpo) = "A80"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sexo": CpoTxt(NCpo) = TxtSexo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "EstadoCivil": CpoTxt(NCpo) = TxtEstadoCivil: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CasaPropria": CpoTxt(NCpo) = TxtCasaPropria: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Dependentes": CpoTxt(NCpo) = TxtDependentes: CpoMas(NCpo) = "9#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A1000"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pai": CpoTxt(NCpo) = TxtPai: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Mae": CpoTxt(NCpo) = TxtMae: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Admissao": CpoTxt(NCpo) = TxtAdmissao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cepempresa": CpoTxt(NCpo) = TxtCepEmpresa: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "Enderecoempresa": CpoTxt(NCpo) = TxtEnderecoEmpresa: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Numeroempresa": CpoTxt(NCpo) = TxtNumeroEmpresa: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "Bairroempresa": CpoTxt(NCpo) = TxtBairroEmpresa: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cargo": CpoTxt(NCpo) = TxtCargo: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: Cpo(NCpo) = "Salario": CpoTxt(NCpo) = TxtSalario: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Outrasrendas": CpoTxt(NCpo) = TxtOutrasRendas: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vlrorendas": CpoTxt(NCpo) = TxtVlrORendas: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cartaoconjuge": CpoTxt(NCpo) = TxtCartaoConjuge: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nomeconjuge": CpoTxt(NCpo) = TxtNomeConjuge: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cgccpfconjuge": CpoTxt(NCpo) = TxtCgcCpfConjuge: CpoMas(NCpo) = "A14"
    NCpo = NCpo + 1: Cpo(NCpo) = "Rgconjuge": CpoTxt(NCpo) = TxtRGConjuge: CpoMas(NCpo) = "A17"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nascconjuge": CpoTxt(NCpo) = TxtNascConjuge: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Profissaoconjuge": CpoTxt(NCpo) = TxtProfissaoConjuge: CpoMas(NCpo) = "A80"
    NCpo = NCpo + 1: Cpo(NCpo) = "Salarioconjuge": CpoTxt(NCpo) = TxtSalarioConjuge: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Refcomlnome1": CpoTxt(NCpo) = TxtRefComlNome1: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Refcomlfone1": CpoTxt(NCpo) = TxtRefComlFone1: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: Cpo(NCpo) = "Refcomlnome2": CpoTxt(NCpo) = TxtRefComlNome2: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Refcomlfone2": CpoTxt(NCpo) = TxtRefComlFone2: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: Cpo(NCpo) = "Banco1": CpoTxt(NCpo) = TxtBanco1: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ctaconj1": CpoTxt(NCpo) = TxtCtaConj1: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Agencia1": CpoTxt(NCpo) = TxtAgencia1: CpoMas(NCpo) = "A7"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conta1": CpoTxt(NCpo) = TxtConta1: CpoMas(NCpo) = "A9"
    NCpo = NCpo + 1: Cpo(NCpo) = "Dataaber1": CpoTxt(NCpo) = TxtDataAber1: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Banco2": CpoTxt(NCpo) = TxtBanco2: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ctaconj2": CpoTxt(NCpo) = TxtCtaConj2: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Agencia2": CpoTxt(NCpo) = TxtAgencia2: CpoMas(NCpo) = "A7"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conta2": CpoTxt(NCpo) = TxtConta2: CpoMas(NCpo) = "A9"
    NCpo = NCpo + 1: Cpo(NCpo) = "Dataaber2": CpoTxt(NCpo) = TxtDataAber2: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Historico": CpoTxt(NCpo) = TxtHistorico: CpoMas(NCpo) = "A1000"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cartaocom": CpoTxt(NCpo) = TxtCartaoCom: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Inclusao": CpoTxt(NCpo) = TxtInclusao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "CartaoAtivo": CpoTxt(NCpo) = TxtAtivo: CpoMas(NCpo) = "A1"
    If Transito = True Then TxtTransito = "X"
    NCpo = NCpo + 1: Cpo(NCpo) = "CartaoTransito": CpoTxt(NCpo) = TxtTransito: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Motivo": CpoTxt(NCpo) = TxtMotivo: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "MotivoObs": CpoTxt(NCpo) = TxtMotivoObs: CpoMas(NCpo) = "A1000"
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        CartaoAntes = TxtCartao
100
        '************************************************************************************************************************
        Cartao = PSqlRegSeq("CadCliente")
        '************************************************************************************************************************
        TxtCartao = Cartao
        CpoTxt(1) = Cartao
        '************************************************************************************************************************
        'TESTANDO JA´ EXISTENTE
        '************************************************************************************************************************
        SQL = "SELECT Cartao FROM CadCliente"
        SQL = SQL + " WHERE "
        SQL = SQL + " Cartao = " + MSqlStr(TxtCartao)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            GoTo 100
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "INSERT INTO CadCliente(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + ", UltimaAlteracao " + Chr(13)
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
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + " ," + Chr(13)
        SQL = SQL + MascRetSql
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If CartaoAntes <> TxtCartao Then MsgBox "Código Alterado ..." + Chr(13) + Chr(13) + "De : " + CartaoAntes + "  Para : " + TxtCartao, vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadCliente SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + MascRet + AspTip
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + Trim(CpoTxt(A)) + AspTip
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                End If
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = " + CpoDad + "  " + Chr(13)
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + Cpo(A) + " = NULL  " + Chr(13)
                End If
            End If
        Next A
        SQL = SQL + ", UltimaAlteracao="
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + "WHERE Cartao=" + AspTip + Cartao + AspTip
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    LblNavegacao = ""
    TxtCartao = ""
    TxtCgcCpf = ""
    TxtNome = ""
    TxtTransito = ""
    TxtAtivo = ""
    TxtCep = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtBairro = ""
    TxtComplemento = ""
    TxtRG = ""
    TxtLoja = ""
    TxtFone = ""
    TxtFoneComl = ""
    TxtNascimento = ""
    TxtProfissao = ""
    TxtSexo = ""
    TxtEstadoCivil = ""
    TxtCasaPropria = ""
    TxtDependentes = ""
    TxtObservacao = ""
    TxtPai = ""
    TxtMae = ""
    TxtEmpresa = ""
    TxtAdmissao = ""
    TxtCepEmpresa = ""
    TxtEnderecoEmpresa = ""
    TxtNumeroEmpresa = ""
    TxtBairroEmpresa = ""
    TxtCargo = ""
    TxtSalario = ""
    TxtOutrasRendas = ""
    TxtVlrORendas = ""
    TxtCartaoConjuge = ""
    TxtNomeConjuge = ""
    TxtCgcCpfConjuge = ""
    TxtRGConjuge = ""
    TxtNascConjuge = ""
    TxtProfissaoConjuge = ""
    TxtSalarioConjuge = ""
    TxtRefComlNome1 = ""
    TxtRefComlFone1 = ""
    TxtRefComlNome2 = ""
    TxtRefComlFone2 = ""
    TxtBanco1 = ""
    TxtCtaConj1 = ""
    TxtSerasa = ""
    TxtAgencia1 = ""
    TxtConta1 = ""
    TxtDataAber1 = ""
    TxtBanco2 = ""
    TxtCtaConj2 = ""
    TxtAgencia2 = ""
    TxtConta2 = ""
    TxtDataAber2 = ""
    TxtHistorico = ""
    TxtCartaoCom = ""
    TxtTipo = ""
    TxtInclusao = ""
    TxtMotivo = ""
    TxtMotivoObs = ""
    LblMotivoDescricao.Caption = ""
    LblCepDescricao.Caption = ""
    LblCepEmpresaDescricao.Caption = ""
    LblTipoDescricao.Caption = ""
    FocoPoint = False
    TxtCartao.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
  If TxtCartao = "" Then TabNavegacao.Tab = TxtCartao.Tag: TxtCartao.SetFocus: Exit Sub
  If TxtCgcCpf = "" Then TabNavegacao.Tab = TxtCgcCpf.Tag: TxtCgcCpf.SetFocus: Exit Sub
  If TxtNome = "" Then TabNavegacao.Tab = TxtNome.Tag: TxtNome.SetFocus: Exit Sub
  If TxtCep = "" Then TabNavegacao.Tab = TxtCep.Tag: TxtCep.SetFocus: Exit Sub
 'If TxtEndereco = "" Then TabNavegacao.Tab = TxtEndereco.Tag: TxtEndereco.SetFocus: Exit Sub
 'If TxtNumero = "" Then TabNavegacao.Tab = TxtNumero.Tag: TxtNumero.SetFocus: Exit Sub
 'If TxtBairro = "" Then TabNavegacao.Tab = TxtBairro.Tag: TxtBairro.SetFocus: Exit Sub
 'If TxtComplemento = "" Then TabNavegacao.Tab = TxtComplemento.Tag: TxtComplemento.SetFocus: Exit Sub
 'If TxtRG = "" Then TabNavegacao.Tab = TxtRG.Tag: TxtRG.SetFocus: Exit Sub
  If TxtLoja = "" Then TabNavegacao.Tab = TxtLoja.Tag: TxtLoja = Left(TxtCartao, 2)
 'If TxtFone = "" Then TabNavegacao.Tab = TxtFone.Tag: TxtFone.SetFocus: Exit Sub
 'If TxtFoneComl = "" Then TabNavegacao.Tab = TxtFoneComl.Tag: TxtFoneComl.SetFocus: Exit Sub
 'If TxtNascimento = "" Then TabNavegacao.Tab = TxtNascimento.Tag: TxtNascimento.SetFocus: Exit Sub
 'If TxtProfissao = "" then                     TabNavegacao.Tab = TxtProfissao.tag:   TxtProfissao.SetFocus: Exit Sub
  If EmpresaFixa <> "00" Then
    If TxtSexo = "" Then TabNavegacao.Tab = TxtSexo.Tag: TxtSexo.SetFocus: Exit Sub
    If TxtEstadoCivil = "" Then TabNavegacao.Tab = TxtEstadoCivil.Tag: TxtEstadoCivil.SetFocus: Exit Sub
    If TxtCasaPropria = "" Then TabNavegacao.Tab = TxtCasaPropria.Tag: TxtCasaPropria.SetFocus: Exit Sub
  End If
 'If TxtDependentes = "" Then TabNavegacao.Tab = TxtDependentes.Tag: TxtDependentes.SetFocus: Exit Sub
 'If TxtObservacao = "" Then TabNavegacao.Tab = TxtObservacao.Tag: TxtObservacao.SetFocus: Exit Sub
 'If TxtPai = "" Then TabNavegacao.Tab = TxtEndereco.Tag: TxtPai.SetFocus: Exit Sub
 'If TxtMae = "" Then TabNavegacao.Tab = TxtMae.Tag: TxtMae.SetFocus: Exit Sub
 'If TxtEmpresa = "" Then TabNavegacao.Tab = TxtEmpresa.Tag: TxtEmpresa.SetFocus: Exit Sub
 'If TxtAdmissao = "" Then TabNavegacao.Tab = TxtAdmissao.Tag: TxtAdmissao.SetFocus: Exit Sub
 'If TxtCepEmpresa = "" Then TabNavegacao.Tab = TxtCepEmpresa.Tag: TxtCepEmpresa.SetFocus: Exit Sub
 'If TxtEnderecoEmpresa = "" Then TabNavegacao.Tab = TxtEnderecoEmpresa.Tag: TxtEnderecoEmpresa.SetFocus: Exit Sub
 'If TxtNumeroEmpresa = "" Then TabNavegacao.Tab = TxtNumeroEmpresa.Tag: TxtNumeroEmpresa.SetFocus: Exit Sub
 'If TxtBairroEmpresa = "" Then TabNavegacao.Tab = TxtBairroEmpresa.Tag: TxtBairroEmpresa.SetFocus: Exit Sub
 'If TxtCargo = "" Then TabNavegacao.Tab = TxtCargo.Tag: TxtCargo.SetFocus: Exit Sub
 'If TxtSalario = "" Then TabNavegacao.Tab = TxtSalario.Tag: TxtSalario.SetFocus: Exit Sub
 'If TxtOutrasRendas = "" Then TabNavegacao.Tab = TxtOutrasRendas.Tag: TxtOutrasRendas.SetFocus: Exit Sub
 'If TxtVlrORendas = "" Then TabNavegacao.Tab = TxtVlrORendas.Tag: TxtVlrORendas.SetFocus: Exit Sub
 'If TxtCartaoConjuge = "" Then TabNavegacao.Tab = TxtCartaoConjuge.Tag: TxtCartaoConjuge.SetFocus: Exit Sub
 'If TxtNomeConjuge = "" Then TabNavegacao.Tab = TxtNomeConjuge.Tag: TxtNomeConjuge.SetFocus: Exit Sub
 'If TxtCgcCpfConjuge = "" Then TabNavegacao.Tab = TxtCgcCpfConjuge.Tag: TxtCgcCpfConjuge.SetFocus: Exit Sub
 'If TxtRGConjuge = "" Then TabNavegacao.Tab = TxtRGConjuge.Tag: TxtRGConjuge.SetFocus: Exit Sub
 'If TxtNascConjuge = "" Then TabNavegacao.Tab = TxtNascConjuge.Tag: TxtNascConjuge.SetFocus: Exit Sub
 'If TxtProfissaoConjuge = "" Then TabNavegacao.Tab = TxtProfissaoConjuge.Tag: TxtProfissaoConjuge.SetFocus: Exit Sub
 'If TxtSalarioConjuge = "" Then TabNavegacao.Tab = TxtSalarioConjuge.Tag: TxtSalarioConjuge.SetFocus: Exit Sub
 'If TxtRefComlNome1 = "" Then TabNavegacao.Tab = TxtRefComlNome1.Tag: TxtRefComlNome1.SetFocus: Exit Sub
 'If TxtRefComlFone1 = "" Then TabNavegacao.Tab = TxtRefComlFone1.Tag: TxtRefComlFone1.SetFocus: Exit Sub
 'If TxtRefComlNome2 = "" Then TabNavegacao.Tab = TxtRefComlNome2.Tag: TxtRefComlNome2.SetFocus: Exit Sub
 'If TxtRefComlFone2 = "" Then TabNavegacao.Tab = TxtRefComlFone2.Tag: TxtRefComlFone2.SetFocus: Exit Sub
 'If TxtBanco1 = "" Then TabNavegacao.Tab = TxtBanco1.Tag: TxtBanco1.SetFocus: Exit Sub
 'If TxtCtaConj1 = "" Then TabNavegacao.Tab = TxtCtaConj1.Tag: TxtCtaConj1.SetFocus: Exit Sub
 'If TxtAgencia1 = "" Then TabNavegacao.Tab = TxtAgencia1.Tag: TxtAgencia1.SetFocus: Exit Sub
 'If TxtConta1 = "" Then TabNavegacao.Tab = TxtConta1.Tag: TxtConta1.SetFocus: Exit Sub
 'If TxtDataAber1 = "" Then TabNavegacao.Tab = TxtDataAber1.Tag: TxtDataAber1.SetFocus: Exit Sub
 'If TxtBanco2 = "" Then TabNavegacao.Tab = TxtBanco2.Tag: TxtBanco2.SetFocus: Exit Sub
 'If TxtCtaConj2 = "" Then TabNavegacao.Tab = TxtCtaConj2.Tag: TxtCtaConj2.SetFocus: Exit Sub
 'If TxtAgencia2 = "" Then TabNavegacao.Tab = TxtAgencia2.Tag: TxtAgencia2.SetFocus: Exit Sub
 'If TxtConta2 = "" Then TabNavegacao.Tab = TxtConta2.Tag: TxtConta2.SetFocus: Exit Sub
 'If TxtDataAber2 = "" Then TabNavegacao.Tab = TxtDataAber2.Tag: TxtDataAber2.SetFocus: Exit Sub
 'If TxtHistorico = "" then TabNavegacao.Tab = TxtHistorico.tag: TxtHistorico.SetFocus: Exit Sub
  If TxtCartaoCom = "" Then TabNavegacao.Tab = TxtCartaoCom.Tag: TxtCartaoCom.SetFocus: Exit Sub
  If TxtTipo = "" Then TabNavegacao.Tab = TxtTipo.Tag: TxtTipo.SetFocus: Exit Sub
 'If TxtInclusao = "" Then TabNavegacao.Tab = TxtInclusao.Tag: TxtInclusao.SetFocus: Exit Sub
  If Opcao <> "C" Then
    Gravar.Enabled = True
    Gravar.SetFocus
    End If
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TxtCartao = "" Then Exit Sub
    If TabNavegacao.Tab = 0 Then TxtCartao.SetFocus: Exit Sub
    If TabNavegacao.Tab = 1 Then TxtProfissao.SetFocus: Exit Sub
    If TabNavegacao.Tab = 2 Then TxtOutrasRendas.SetFocus: Exit Sub
    If TabNavegacao.Tab = 3 Then TxtCartaoConjuge.SetFocus: Exit Sub
    If TabNavegacao.Tab = 4 Then TxtRefComlNome1.SetFocus: Exit Sub
    If TabNavegacao.Tab = 5 Then TxtBanco1.SetFocus: Exit Sub
    If TabNavegacao.Tab = 6 Then TxtTipo.SetFocus: Exit Sub
    If TabNavegacao.Tab = 7 Then TxtMotivo.SetFocus: Exit Sub
End Sub
Private Sub TabNavegacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    TxtCartao.ToolTipText = ""
    If Button.Key = "CmdIncluir" Then
        TxtCartao.ToolTipText = "Duplo CLick para Trazer Próximo Código Disponível"
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao.SetFocus
    End If
    If Button.Key = "CmdLimite" Then
        Opcao = "L"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao.SetFocus
    End If
    If Button.Key = "CmdAtivar" Then
        Opcao = "X"
        Desativa_Botao
        Gravar.Caption = "&Ativar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao.SetFocus
    End If
    If Button.Key = "CmdFinal" Then
        Opcao = "T"
        Desativa_Botao
        Gravar.Caption = "&Transito Final-Remetido Loja"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCartao.SetFocus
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
        OptCartao.Visible = True
        OptNome.Visible = True
        Navega.Visible = True
        OptCartao.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmCobRelCliente.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadCliente.Show
    End If
    If Button.Key = "CmdTipo" Then
        FrmCadClienteTipo.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
   If Button.Key = "CmdReSize" Then
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    End If

End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Cartao <> TxtCartao Then
            SQL = "SELECT Cartao FROM CADCLIENTE WHERE Cartao = " + MSqlStr(TxtCartao)
            Set TblCadCliente = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadCliente.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                TxtCartao.SetFocus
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
    OptCartao_Click
    Proximo.SetFocus
    Exit Sub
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
    TxtCartao.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCadCliente.MoveFirst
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
    If TblCadCliente.BOF Then Exit Sub
    TblCadCliente.MovePrevious
    If TblCadCliente.BOF Then Exit Sub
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
    If TblCadCliente.EOF Then Exit Sub
    TblCadCliente.MoveNext
    If TblCadCliente.EOF Then Exit Sub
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
    TblCadCliente.MoveLast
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
    TblCadCliente.MoveFirst
    TblCadCliente.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCartao_Click()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registro FROM CadCliente"
    SQL = SQL + " WHERE CartaoAtivo = " + MSqlStr("X")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Min = 0
    Navega.Max = TblCons("Registro")
    Set TblCadCliente = Nothing
    Navega.SelStart = 1
    '****************************************************************************************************************************
    SQL = "SELECT Cartao FROM CadCliente"
    Set TblCadCliente = AbreTabela.SqlSELECT(SQL)
    SQL = SQL + " WHERE CartaoAtivo = " + MSqlStr("X")
    SQL = SQL + " ORDER BY Cartao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCartao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) AS Registro FROM CadCliente"
    SQL = SQL + " WHERE CartaoAtivo = " + MSqlStr("X")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Navega.Min = 0
    Navega.Max = TblCons("Registro")
    Set TblCadCliente = Nothing
    Navega.SelStart = 1
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM CadCliente"
    Set TblCadCliente = AbreTabela.SqlSELECT(SQL)
    SQL = SQL + " WHERE CartaoAtivo = " + MSqlStr("X")
    SQL = SQL + " ORDER BY Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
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
Private Sub TxtCartao_DblClick()
    If Opcao = "I" Then
        TxtCartao = PSqlRegSeq("CadCliente")
    End If
End Sub
Private Sub TxtCartao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCartao.SelStart = 0
    TxtCartao.SelLength = Len(TxtCartao)
    TxtCartao.BackColor = &H80000016
End Sub
Private Sub TxtCartao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCartao = ""
        FocoPoint = True
        Set Foco = FrmCadCliente.TxtCartao
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCartao_LostFocus()
    Dim Temp As Long
    Temp = CLng(Time)
    TxtCartao.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        GoTo 10
    End If
    If FocoPoint = True Then GoTo 10
    If TxtCartao = "" Then
        Limpa_Campos
        Ativa_Botao
        GoTo 10
    End If
    If TxtCartao = "" Then GoTo 10
    MascTip = "#######": MascCpo = TxtCartao: Mascara: TxtCartao = MascRet
    LblNavegacao = "Cartão:" + TxtCartao + " - " + TxtNome + " Cnpj/Cpf : " + TxtCgcCpf
    If Opcao = "E" Then
        SQL = "SELECT COUNT(*) AS Qtd FROM CobDoc WHERE Cartao = " + MSqlStr(TxtCartao)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If TblCons("Qtd") <> 0 Then
                Ms = "Existem " + CStr(TblCons("Qtd")) + " vinculado a este cartão" + Chr(13) + Chr(13)
                Ms = Ms + "Favor localizá-los e tomar AS medidas" + Chr(13)
                Ms = Ms + "necessárias antes de excluir..."
                MsgBox Ms, vbCritical, "Atenção !!!"
                TxtCartao.SetFocus
                GoTo 10
            End If
        End If
    End If
    SQL = "SELECT Cartao FROM CADCLIENTE WHERE Cartao = " + MSqlStr(TxtCartao)
    Set TblCadCliente = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadCliente.EOF) Then
        If Opcao = "X" Then
            Ler_Tabela
            If TxtAtivo = "X" Then
                MsgBox "CARTÃO JÁ ATIVO", vbCritical, "Atenção !!!"
                Limpa_Campos
                TxtCartao.SetFocus
                GoTo 10
            End If
            If IsNull(TxtTransito) Then
                MsgBox "NÃO pode ser ativado , deverá estar em transito ...", vbCritical, "Atenção !!!"
                Limpa_Campos
                TxtCartao.SetFocus
                GoTo 10
            End If
            If InStr(TxtNome, "INCLUIDO DIRETAMENTE") <> 0 Then
                MsgBox "NÃO pode ser ativado", vbCritical, "Atenção !!!"
                Limpa_Campos
                TxtCartao.SetFocus
                GoTo 10
            End If
            Gravar.Enabled = True
            Gravar.SetFocus
            GoTo 10
        End If
        If Opcao = "T" Then
            Ler_Tabela
            If Trim(TxtTransito) = "" Then
                MsgBox "CARTÃO NÃO ESTÁ EM TRANSITO", vbCritical, "Atenção !!!"
                Limpa_Campos
                TxtCartao.SetFocus
                GoTo 10
            End If
            If TxtTransito <> "C" Then
                MsgBox "CARTÃO NÃO ENVIADO PARA CONFEÇÃO", vbCritical, "Atenção !!!"
                Limpa_Campos
                TxtCartao.SetFocus
                GoTo 10
            End If
            Gravar.Enabled = True
            Gravar.SetFocus
            GoTo 10
        End If
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtCartao.SetFocus
            GoTo 10
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            GoTo 10
        End If
        If Opcao = "L" Then
            Ler_Tabela
            TabNavegacao.Tab = 6
            TxtTipo.SetFocus
            GoTo 10
        End If
        If Opcao = "A" Then Ler_Tabela: GoTo 10
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: GoTo 10
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: GoTo 10
    Else
        If Opcao = "A" Or Opcao = "L" Or Opcao = "E" Or Opcao = "V" Or Opcao = "X" Or Opcao = "T" Then
            MsgBox "Não Cadastrado ...", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtCartao.SetFocus
            GoTo 10
        End If
    End If
10
End Sub
Private Sub TxtCgccpf_GotFocus()
    TxtCgcCpf.SelStart = 0
    TxtCgcCpf.SelLength = Len(TxtCgcCpf)
    TxtCgcCpf.BackColor = &H80000016
End Sub
Private Sub TxtCgccpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCgccpf_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCgcCpf_LostFocus()
    If Len(TxtCgcCpf) > 0 Then
        MsgInvCgcCpf = True
        GetCgcCpf = TxtCgcCpf
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCgcCpf.SetFocus
            Exit Sub
        End If
        MascTip = "##############": MascCpo = TxtCgcCpf: Mascara: TxtCgcCpf = MascRet
        LblNavegacao = "Cartão:" + TxtCartao + " - " + TxtNome + " Cnpj/Cpf : " + TxtCgcCpf
        If Opcao = "I" Or Opcao = "A" Then
            SQL = "SELECT Cartao, Nome FROM CadCliente WHERE CgcCpf = " + AspTip + TxtCgcCpf + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                If TblCons("Cartao") <> TxtCartao Then
                    MsgBox "Cnpj/Cpf Já Cadastrado para o Cartão : " + TblCons("Cartao") + Chr(13) + Chr(13) + "Nome :" + TblCons("Nome"), vbCritical, "Atenção !!!"
                    Set TblCons = Nothing
                    TxtCgcCpf.SetFocus
                    Exit Sub
                End If
            End If
            Set TblCons = Nothing
            SQL = "SELECT Cartao, Nome ,NomeConjuge FROM CadCliente WHERE CgcCpfConjuge = " + AspTip + TxtCgcCpf + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                If TblCons("Cartao") <> TxtCartao Then
                    MsgBox UCase("Cnpj/Cpf Já Cadastrado para o Conjuge do Cartão : " + TblCons("Cartao") + Chr(13) + Chr(13) + "Nome :" + TblCons("Nome") + Chr(13) + Chr(13) + "Conj:" + TblCons("NomeConjuge")), vbExclamation, "Atenção !!!"
                    If TxtCgcCpf.Enabled Then TxtCgcCpf.SetFocus
                    Exit Sub
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
    TxtCgcCpf.BackColor = &H80000005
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
    If TxtNome <> "" Then
        If Left(TxtNome, 1) < "A" Or Left(TxtNome, 1) > "Z" Then
            MsgBox "OBRIGATORIO COMEÇAR ENTRE (A e Z) ...", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 0
            TxtNome.SetFocus: Exit Sub
        End If
    End If
    LblNavegacao = "Cartão:" + TxtCartao + " - " + TxtNome + " Cnpj/Cpf : " + TxtCgcCpf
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
        Set Foco = FrmCadCliente.TxtCep
        If EmpresaFixa = "00" Then
            FrmGridCepPadrao.Show
        Else
            FrmGridCep.Show
        End If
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCep_LostFocus()
    TxtCep.BackColor = &H80000005
    MensStatusBar ""
    If TxtCep = "" Then Exit Sub
    If Val(TxtCep) = 0 Then
       MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
       MsgBox "CEP INVALIDO !!!", vbExclamation, "Atenção !!!"
       TxtCep.SetFocus
       Exit Sub
    End If
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
        DescricaoCep
    End If
     If Mid(TxtCep, 6, 3) = "000" Then
        MsgBox "CEP GENÉRICO !!!", vbExclamation, "Atenção !!!"
    End If
End Sub
Private Sub DescricaoCep()
    If TxtCep <> "" Then
        CepPadrao = TxtCep: VerCepPadrao
    End If
    On Error Resume Next
    SQL = "SELECT * FROM Cep WHERE Codigo = " + AspTip + TxtCep + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        TxtEndereco.Locked = False: If Not (IsNull(TblCons("Endereco"))) Then TxtEndereco.Locked = True
        If Right(TxtCep, 3) = "000" Then TxtEndereco.Locked = False
        TxtEndereco = TblCons("Endereco")
        TxtBairro.Locked = False: If Not (IsNull(TblCons("Bairro"))) Then TxtBairro.Locked = True
        If Right(TxtCep, 3) = "000" Then TxtBairro.Locked = False
        TxtBairro = TblCons("Bairro")
    Else
        LblCepDescricao.Caption = ""
        If TxtCep <> "" Then
            MsgBox "CEP Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCep = ""
            If EmpresaFixa = "00" Then TxtCep.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEndereco_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        Transfer = TxtCep
        FocoPoint = True
        Set Foco = FrmCadCliente.TxtEndereco
        FrmGridCepEndRua.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtComplemento_GotFocus()
    TxtComplemento.SelStart = 0
    TxtComplemento.SelLength = Len(TxtComplemento)
    TxtComplemento.BackColor = &H80000016
End Sub
Private Sub TxtComplemento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtComplemento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
End Sub
Private Sub TxtRg_GotFocus()
    TxtRG.SelStart = 0
    TxtRG.SelLength = Len(TxtRG)
    TxtRG.BackColor = &H80000016
End Sub
Private Sub TxtRg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRg_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRg_LostFocus()
    TxtRG.BackColor = &H80000005
End Sub
Private Sub TxtLoja_GotFocus()
    TxtLoja.SelStart = 0
    TxtLoja.SelLength = Len(TxtLoja)
    TxtLoja.BackColor = &H80000016
End Sub
Private Sub TxtLoja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLoja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLoja_LostFocus()
    TxtLoja.BackColor = &H80000005
    If Len(TxtLoja) <> 0 And Val(TxtLoja) <> 0 Then
        MascTip = "##": MascCpo = TxtLoja: Mascara: TxtLoja = MascRet
        SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtLoja + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Me.Hide
            MsgBox "Loja NÃO Cadastrada ...", vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            TxtLoja.SetFocus
        End If
    End If
End Sub
Private Sub TxtFone_GotFocus()
    TxtFone.SelStart = 0
    TxtFone.SelLength = Len(TxtFone)
    TxtFone.BackColor = &H80000016
End Sub
Private Sub TxtFone_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFone_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFone_LostFocus()
    TxtFone.BackColor = &H80000005
End Sub
Private Sub TxtFonecoml_GotFocus()
    TxtFoneComl.SelStart = 0
    TxtFoneComl.SelLength = Len(TxtFoneComl)
    TxtFoneComl.BackColor = &H80000016
End Sub
Private Sub TxtFonecoml_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFonecoml_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFonecoml_LostFocus()
    TxtFoneComl.BackColor = &H80000005
End Sub
Private Sub TxtNascimento_GotFocus()
    TxtNascimento.SelStart = 0
    TxtNascimento.SelLength = Len(TxtNascimento)
    TxtNascimento.BackColor = &H80000016
End Sub
Private Sub TxtNascimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNascimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNascimento_LostFocus()
    TxtNascimento.BackColor = &H80000005
    If Len(TxtNascimento) <> 0 Then
        Set Foco = FrmCadCliente.TxtNascimento
        MascTip = "##/##/####": MascCpo = TxtNascimento: Mascara: TxtNascimento = MascRet
    End If
End Sub
Private Sub TxtAtivo_DblClick()
    If Dba = False Then Exit Sub
    If Trim(TxtAtivo) = "" Then TxtAtivo = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtAtivo) = "X" Then TxtAtivo = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtAtivo_GotFocus()
    TxtAtivo.SelStart = 0
    TxtAtivo.SelLength = Len(TxtAtivo)
    TxtAtivo.BackColor = &H80000016
End Sub
Private Sub TxtAtivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAtivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtAtivo_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAtivo_LostFocus()
    TxtAtivo.BackColor = &H80000005
End Sub
Private Sub TxtSexo_GotFocus()
    TxtSexo.SelStart = 0
    TxtSexo.SelLength = Len(TxtSexo)
    TxtSexo.BackColor = &H80000016
End Sub
Private Sub TxtSexo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("M") Or KeyAscii = Asc("F")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSexo_LostFocus()
    TxtSexo.BackColor = &H80000005
End Sub
Private Sub TxtEstadoCivil_GotFocus()
    TxtEstadoCivil.SelStart = 0
    TxtEstadoCivil.SelLength = Len(TxtEstadoCivil)
    TxtEstadoCivil.BackColor = &H80000016
End Sub
Private Sub TxtEstadoCivil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEstadoCivil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("C") Or KeyAscii = Asc("S") Or KeyAscii = Asc("V") Or KeyAscii = Asc("D") Or KeyAscii = Asc("O")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEstadoCivil_LostFocus()
    TxtEstadoCivil.BackColor = &H80000005
End Sub
Private Sub TxtCasaPropria_GotFocus()
    TxtCasaPropria.SelStart = 0
    TxtCasaPropria.SelLength = Len(TxtCasaPropria)
    TxtCasaPropria.BackColor = &H80000016
End Sub
Private Sub TxtCasaPropria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCasaPropria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("S") Or KeyAscii = Asc("N")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCasaPropria_LostFocus()
    TxtCasaPropria.BackColor = &H80000005
End Sub
Private Sub TxtProfissao_GotFocus()
    TxtProfissao.SelStart = 0
    TxtProfissao.SelLength = Len(TxtProfissao)
    TxtProfissao.BackColor = &H80000016
End Sub
Private Sub TxtProfissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 0: TxtMae.SetFocus
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProfissao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtProfissao_LostFocus()
    TxtProfissao.BackColor = &H80000005
End Sub
Private Sub TxtDependentes_GotFocus()
    TxtDependentes.SelStart = 0
    TxtDependentes.SelLength = Len(TxtDependentes)
    TxtDependentes.BackColor = &H80000016
End Sub
Private Sub TxtDependentes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDependentes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDependentes_LostFocus()
    TxtDependentes.BackColor = &H80000005
    If Len(TxtDependentes) <> 0 Then
        MascTip = "9#": MascCpo = TxtDependentes: Mascara: TxtDependentes = MascRet
    End If
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtPai_GotFocus()
    TxtPai.SelStart = 0
    TxtPai.SelLength = Len(TxtPai)
    TxtPai.BackColor = &H80000016
End Sub
Private Sub TxtPai_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPai_KeyPress(KeyAscii As Integer)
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
Private Sub TxtPai_LostFocus()
    TxtPai.BackColor = &H80000005
End Sub
Private Sub TxtMae_GotFocus()
    TxtMae.SelStart = 0
    TxtMae.SelLength = Len(TxtMae)
    TxtMae.BackColor = &H80000016
End Sub
Private Sub TxtMae_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 1: TxtProfissao.SetFocus
End Sub
Private Sub TxtMae_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 1: TxtProfissao.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMae_LostFocus()
    TxtMae.BackColor = &H80000005
End Sub
Private Sub TxtEmpresa_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmCadClienteConvenio.Show
    End If
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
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
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtAdmissao_GotFocus()
    TxtAdmissao.SelStart = 0
    TxtAdmissao.SelLength = Len(TxtAdmissao)
    TxtAdmissao.BackColor = &H80000016
End Sub
Private Sub TxtAdmissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAdmissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAdmissao_LostFocus()
    TxtAdmissao.BackColor = &H80000005
    If Len(TxtAdmissao) <> 0 Then
        Set Foco = FrmCadCliente.TxtAdmissao
        MascTip = "##/##/####": MascCpo = TxtAdmissao: Mascara: TxtAdmissao = MascRet
    End If
End Sub
Private Sub TxtCepempresa_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCepEmpresa.SelStart = 0
    TxtCepEmpresa.SelLength = Len(TxtCepEmpresa)
    TxtCepEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtCepempresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCepEmpresa = ""
        FocoPoint = True
        Set Foco = FrmCadCliente.TxtCepEmpresa
        If EmpresaFixa = "00" Then
            FrmGridCepPadrao.Show
        Else
            FrmGridCep.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCepempresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCepempresa_LostFocus()
    TxtCepEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCepEmpresa) <> 0 Then
        MascTip = "########": MascCpo = TxtCepEmpresa: Mascara: TxtCepEmpresa = MascRet
        DescricaoCepempresa
    End If
End Sub
Private Sub DescricaoCepempresa()
    
    If EmpresaFixa = "00" Then
        CepPadrao = TxtCepEmpresa: VerCepPadrao
    End If
    On Error Resume Next
    SQL = "SELECT * FROM Cep WHERE Codigo = " + AspTip + TxtCepEmpresa + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepEmpresaDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        TxtEnderecoEmpresa = TblCons("Endereco")
        TxtEnderecoEmpresa.Locked = False: If Not (IsNull(TblCons("Endereco"))) Then TxtEnderecoEmpresa.Locked = True
        If Right(TxtCepEmpresa, 3) = "000" Then TxtEnderecoEmpresa.Locked = False
        TxtBairroEmpresa = TblCons("Bairro")
        TxtBairroEmpresa.Locked = False: If Not (IsNull(TblCons("Bairro"))) Then TxtBairroEmpresa.Locked = True
        If Right(TxtBairroEmpresa, 3) = "000" Then TxtBairroEmpresa.Locked = False
    Else
        LblCepEmpresaDescricao.Caption = ""
        If TxtCepEmpresa <> "" Then
            MsgBox "Cep Empresa Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCepEmpresa = ""
            If EmpresaFixa = "00" Then TxtCepEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEnderecoempresa_GotFocus()
    TxtEnderecoEmpresa.SelStart = 0
    TxtEnderecoEmpresa.SelLength = Len(TxtEnderecoEmpresa)
    TxtEnderecoEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEnderecoempresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEnderecoempresa_KeyPress(KeyAscii As Integer)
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
Private Sub TxtEnderecoempresa_LostFocus()
    TxtEnderecoEmpresa.BackColor = &H80000005
End Sub
Private Sub TxtNumeroempresa_GotFocus()
    TxtNumeroEmpresa.SelStart = 0
    TxtNumeroEmpresa.SelLength = Len(TxtNumeroEmpresa)
    TxtNumeroEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtNumeroempresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNumeroempresa_KeyPress(KeyAscii As Integer)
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
Private Sub TxtNumeroempresa_LostFocus()
    TxtNumeroEmpresa.BackColor = &H80000005
End Sub
Private Sub TxtBairroempresa_GotFocus()
    TxtBairroEmpresa.SelStart = 0
    TxtBairroEmpresa.SelLength = Len(TxtBairroEmpresa)
    TxtBairroEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtBairroempresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBairroempresa_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBairroempresa_LostFocus()
    TxtBairroEmpresa.BackColor = &H80000005
End Sub
Private Sub TxtCargo_GotFocus()
    TxtCargo.SelStart = 0
    TxtCargo.SelLength = Len(TxtCargo)
    TxtCargo.BackColor = &H80000016
End Sub
Private Sub TxtCargo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCargo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCargo_LostFocus()
    TxtCargo.BackColor = &H80000005
End Sub
Private Sub TxtSalario_GotFocus()
    TxtSalario.SelStart = 0
    TxtSalario.SelLength = Len(TxtSalario)
    TxtSalario.BackColor = &H80000016
End Sub
Private Sub TxtSalario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 2: TxtOutrasRendas.SetFocus
End Sub
Private Sub TxtSalario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 2: TxtOutrasRendas.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSalario_LostFocus()
    TxtSalario.BackColor = &H80000005
    If Len(TxtSalario) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSalario: Mascara: TxtSalario = MascRet
    End If
    Rendas
End Sub
Private Sub TxtOutrasrendas_GotFocus()
    TxtOutrasRendas.SelStart = 0
    TxtOutrasRendas.SelLength = Len(TxtOutrasRendas)
    TxtOutrasRendas.BackColor = &H80000016
End Sub
Private Sub TxtOutrasrendas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 1: TxtSalario.SetFocus
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtOutrasrendas_KeyPress(KeyAscii As Integer)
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
Private Sub TxtOutrasrendas_LostFocus()
    TxtOutrasRendas.BackColor = &H80000005
End Sub
Private Sub TxtVlrorendas_GotFocus()
    TxtVlrORendas.SelStart = 0
    TxtVlrORendas.SelLength = Len(TxtVlrORendas)
    TxtVlrORendas.BackColor = &H80000016
End Sub
Private Sub TxtVlrorendas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 3: TxtCartaoConjuge.SetFocus
End Sub
Private Sub TxtVlrorendas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 3: TxtCartaoConjuge.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVlrorendas_LostFocus()
    TxtVlrORendas.BackColor = &H80000005
    If Len(TxtVlrORendas) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtVlrORendas: Mascara: TxtVlrORendas = MascRet
    End If
    Rendas
End Sub
Private Sub TxtCartaoConjuge_GotFocus()
    TxtCartaoConjuge.SelStart = 0
    TxtCartaoConjuge.SelLength = Len(TxtCartaoConjuge)
    TxtCartaoConjuge.BackColor = &H80000016
End Sub
Private Sub TxtCartaoConjuge_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 2: TxtVlrORendas.SetFocus
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartaoConjuge_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("S") Or KeyAscii = Asc("N")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCartaoConjuge_LostFocus()
    TxtCartaoConjuge.BackColor = &H80000005
End Sub
Private Sub TxtNomeconjuge_GotFocus()
    TxtNomeConjuge.SelStart = 0
    TxtNomeConjuge.SelLength = Len(TxtNomeConjuge)
    TxtNomeConjuge.BackColor = &H80000016
End Sub
Private Sub TxtNomeconjuge_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNomeconjuge_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Trim(TxtNomeConjuge) = "" Then
            TabNavegacao.Tab = 4
            TxtCartaoConjuge = "N"
            TxtRefComlNome1.SetFocus
            Exit Sub
        Else
            KeyAscii = 0
            SendKeys "{TAB}"
            Exit Sub
        End If
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNomeconjuge_LostFocus()
    TxtNomeConjuge.BackColor = &H80000005
End Sub
Private Sub TxtCgccpfconjuge_GotFocus()
    TxtCgcCpfConjuge.SelStart = 0
    TxtCgcCpfConjuge.SelLength = Len(TxtCgcCpfConjuge)
    TxtCgcCpfConjuge.BackColor = &H80000016
End Sub
Private Sub TxtCgccpfconjuge_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCgccpfconjuge_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCgccpfConjuge_LostFocus()
    If Len(TxtCgcCpfConjuge) > 0 Then
        MsgInvCgcCpf = True
        GetCgcCpf = TxtCgcCpf
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCgcCpfConjuge.SetFocus
            Exit Sub
        End If
        MascTip = "##############": MascCpo = TxtCgcCpfConjuge: Mascara: TxtCgcCpfConjuge = MascRet
    End If
    TxtCgcCpfConjuge.BackColor = &H80000005
End Sub
Private Sub TxtRgconjuge_GotFocus()
    TxtRGConjuge.SelStart = 0
    TxtRGConjuge.SelLength = Len(TxtRGConjuge)
    TxtRGConjuge.BackColor = &H80000016
End Sub
Private Sub TxtRgconjuge_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRgconjuge_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRgconjuge_LostFocus()
    TxtRGConjuge.BackColor = &H80000005
End Sub
Private Sub TxtNascconjuge_GotFocus()
    TxtNascConjuge.SelStart = 0
    TxtNascConjuge.SelLength = Len(TxtNascConjuge)
    TxtNascConjuge.BackColor = &H80000016
End Sub
Private Sub TxtNascconjuge_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNascconjuge_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNascconjuge_LostFocus()
    TxtNascConjuge.BackColor = &H80000005
    If Len(TxtNascConjuge) <> 0 Then
        Set Foco = FrmCadCliente.TxtNascConjuge
        MascTip = "##/##/####": MascCpo = TxtNascConjuge: Mascara: TxtNascConjuge = MascRet
    End If
End Sub
Private Sub TxtProfissaoconjuge_GotFocus()
    TxtProfissaoConjuge.SelStart = 0
    TxtProfissaoConjuge.SelLength = Len(TxtProfissaoConjuge)
    TxtProfissaoConjuge.BackColor = &H80000016
End Sub
Private Sub TxtProfissaoconjuge_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtProfissaoconjuge_KeyPress(KeyAscii As Integer)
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
Private Sub TxtProfissaoconjuge_LostFocus()
    TxtProfissaoConjuge.BackColor = &H80000005
End Sub
Private Sub TxtSalarioconjuge_GotFocus()
    TxtSalarioConjuge.SelStart = 0
    TxtSalarioConjuge.SelLength = Len(TxtSalarioConjuge)
    TxtSalarioConjuge.BackColor = &H80000016
End Sub
Private Sub TxtSalarioconjuge_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 4: TxtRefComlNome1.SetFocus
End Sub
Private Sub TxtSalarioconjuge_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 4: TxtRefComlNome1.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSalarioconjuge_LostFocus()
    TxtSalarioConjuge.BackColor = &H80000005
    If Len(TxtSalarioConjuge) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSalarioConjuge: Mascara: TxtSalarioConjuge = MascRet
    End If
    Rendas
End Sub
Private Sub TxtRefcomlnome1_GotFocus()
    TxtRefComlNome1.SelStart = 0
    TxtRefComlNome1.SelLength = Len(TxtRefComlNome1)
    TxtRefComlNome1.BackColor = &H80000016
End Sub
Private Sub TxtRefcomlnome1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 3: TxtSalarioConjuge.SetFocus
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRefcomlnome1_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRefcomlnome1_LostFocus()
    TxtRefComlNome1.BackColor = &H80000005
End Sub
Private Sub TxtRefcomlfone1_GotFocus()
    TxtRefComlFone1.SelStart = 0
    TxtRefComlFone1.SelLength = Len(TxtRefComlFone1)
    TxtRefComlFone1.BackColor = &H80000016
End Sub
Private Sub TxtRefcomlfone1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRefcomlfone1_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRefcomlfone1_LostFocus()
    TxtRefComlFone1.BackColor = &H80000005
End Sub
Private Sub TxtRefcomlnome2_GotFocus()
    TxtRefComlNome2.SelStart = 0
    TxtRefComlNome2.SelLength = Len(TxtRefComlNome2)
    TxtRefComlNome2.BackColor = &H80000016
End Sub
Private Sub TxtRefcomlnome2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRefcomlnome2_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRefcomlnome2_LostFocus()
    TxtRefComlNome2.BackColor = &H80000005
End Sub
Private Sub TxtRefcomlfone2_GotFocus()
    TxtRefComlFone2.SelStart = 0
    TxtRefComlFone2.SelLength = Len(TxtRefComlFone2)
    TxtRefComlFone2.BackColor = &H80000016
End Sub
Private Sub TxtRefcomlfone2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 5: TxtBanco1.SetFocus
End Sub
Private Sub TxtRefcomlfone2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 5: TxtBanco1.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRefcomlfone2_LostFocus()
    TxtRefComlFone2.BackColor = &H80000005
End Sub
Private Sub TxtBanco1_GotFocus()
    TxtBanco1.SelStart = 0
    TxtBanco1.SelLength = Len(TxtBanco1)
    TxtBanco1.BackColor = &H80000016
End Sub
Private Sub TxtBanco1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 4: TxtRefComlFone2.SetFocus
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco1_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBanco1_LostFocus()
    If Len(Trim(TxtBanco1)) = 0 Then
        TxtCtaConj1 = "N"
    Else
        TxtCtaConj1 = "S"
    End If
    TxtBanco1.BackColor = &H80000005
End Sub
Private Sub TxtAgencia1_GotFocus()
    TxtAgencia1.SelStart = 0
    TxtAgencia1.SelLength = Len(TxtAgencia1)
    TxtAgencia1.BackColor = &H80000016
End Sub
Private Sub TxtAgencia1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAgencia1_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAgencia1_LostFocus()
    TxtAgencia1.BackColor = &H80000005
End Sub
Private Sub TxtConta1_GotFocus()
    TxtConta1.SelStart = 0
    TxtConta1.SelLength = Len(TxtConta1)
    TxtConta1.BackColor = &H80000016
End Sub
Private Sub TxtConta1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConta1_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConta1_LostFocus()
    TxtConta1.BackColor = &H80000005
End Sub
Private Sub TxtDataaber1_GotFocus()
    TxtDataAber1.SelStart = 0
    TxtDataAber1.SelLength = Len(TxtDataAber1)
    TxtDataAber1.BackColor = &H80000016
End Sub
Private Sub TxtDataaber1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataaber1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataaber1_LostFocus()
    TxtDataAber1.BackColor = &H80000005
    If Len(TxtDataAber1) <> 0 Then
        Set Foco = FrmCadCliente.TxtDataAber1
        MascTip = "##/##/####": MascCpo = TxtDataAber1: Mascara: TxtDataAber1 = MascRet
    End If
End Sub
Private Sub TxtCtaConj1_GotFocus()
    TxtCtaConj1.SelStart = 0
    TxtCtaConj1.SelLength = Len(TxtCtaConj1)
    TxtCtaConj1.BackColor = &H80000016
End Sub
Private Sub TxtCtaConj1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCtaConj1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("S") Or KeyAscii = Asc("N")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaConj1_LostFocus()
    TxtCtaConj1.BackColor = &H80000005
End Sub
Private Sub TxtBanco2_GotFocus()
    TxtBanco2.SelStart = 0
    TxtBanco2.SelLength = Len(TxtBanco2)
    TxtBanco2.BackColor = &H80000016
End Sub
Private Sub TxtBanco2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Trim(TxtBanco2) = "" Then
            TabNavegacao.Tab = 6
            TxtHistorico.SetFocus: Exit Sub
        Else
            KeyAscii = 0
            SendKeys "{TAB}"
            Exit Sub
        End If
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBanco2_LostFocus()
    If Len(Trim(TxtBanco2)) = 0 Then
        TxtCtaConj2 = "N"
    Else
        TxtCtaConj2 = "S"
    End If
    TxtBanco2.BackColor = &H80000005
End Sub
Private Sub TxtAgencia2_GotFocus()
    TxtAgencia2.SelStart = 0
    TxtAgencia2.SelLength = Len(TxtAgencia2)
    TxtAgencia2.BackColor = &H80000016
End Sub
Private Sub TxtAgencia2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAgencia2_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAgencia2_LostFocus()
    TxtAgencia2.BackColor = &H80000005
End Sub
Private Sub TxtConta2_GotFocus()
    TxtConta2.SelStart = 0
    TxtConta2.SelLength = Len(TxtConta2)
    TxtConta2.BackColor = &H80000016
End Sub
Private Sub TxtConta2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConta2_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConta2_LostFocus()
    TxtConta2.BackColor = &H80000005
End Sub
Private Sub TxtDataaber2_GotFocus()
    TxtDataAber2.SelStart = 0
    TxtDataAber2.SelLength = Len(TxtDataAber2)
    TxtDataAber2.BackColor = &H80000016
End Sub
Private Sub TxtDataaber2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDataaber2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataaber2_LostFocus()
    TxtDataAber2.BackColor = &H80000005
    If Len(TxtDataAber2) <> 0 Then
        Set Foco = FrmCadCliente.TxtDataAber2
        MascTip = "##/##/####": MascCpo = TxtDataAber2: Mascara: TxtDataAber2 = MascRet
    End If
End Sub
Private Sub TxtCtaConj2_GotFocus()
    TxtCtaConj2.SelStart = 0
    TxtCtaConj2.SelLength = Len(TxtCtaConj2)
    TxtCtaConj2.BackColor = &H80000016
End Sub
Private Sub TxtCtaConj2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = 6: TxtTipo.SetFocus
End Sub
Private Sub TxtCtaConj2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = 6: TxtTipo.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("S") Or KeyAscii = Asc("N")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCtaConj2_LostFocus()
    TxtCtaConj2.BackColor = &H80000005
End Sub
Private Sub TxtHistorico_GotFocus()
    TxtHistorico.SelStart = 0
    TxtHistorico.SelLength = Len(TxtHistorico)
    TxtHistorico.BackColor = &H80000016
End Sub
Private Sub TxtHistorico_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtHistorico_KeyPress(KeyAscii As Integer)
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
Private Sub TxtHistorico_LostFocus()
    TxtHistorico.BackColor = &H80000005
End Sub
Private Sub TxtTipo_GotFocus()
    If Val(EmpresaFixa) <> 0 And Opcao <> "I" Then Exit Sub
    If Opcao = "A" Or Opcao = "C" Then
        Msg = MsgBox("Deseja Alterar o Tipo", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbNo Then GoTo 1000
    End If
    SQL = "SELECT * FROM CadClienteTipo ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    TxtTipo = "01"
    If LblSomaRendas = "" Then
        SQL = "SELECT * FROM CadClienteTipo WHERE  Codigo = " + AspTip + "01" + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        GoTo 100
    End If
    While Not (TblCons.EOF)
        If CDbl(LblSomaRendas) >= TblCons("FaixaInicial") And CDbl(LblSomaRendas) <= TblCons("FaixaFinal") Then GoTo 100
        TblCons.MoveNext
    Wend
    GoTo 1000
100
    TxtTipo = TblCons("Codigo")
    MascTip = "R$99999999999#.##": MascCpo = TblCons("Limite"): Mascara
    LblTipoDescricao = "Limite de " + MascRet
1000
    Set TblCons = Nothing
    DescricaoTipo
    MensStatusBar "[F1]-Grid"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipo = ""
        FocoPoint = True
        Set Foco = FrmCadCliente.TxtTipo
        FrmGridCadClienteTipoLim.Show
    End If
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 5: TxtCtaConj2.SetFocus
    If KeyCode = vbKeyDown Then: CmdOkEfetivar.SetFocus: Exit Sub
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipo) <> 0 Then
        MascTip = "##": MascCpo = TxtTipo: Mascara: TxtTipo = MascRet
        DescricaoTipo
    End If
End Sub
Private Sub DescricaoTipo()
    If TxtTipo = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadClienteTipo WHERE Codigo = " + AspTip + TxtTipo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MascTip = "R$999.999.99#,##": MascCpo = TblCons("Limite"): Mascara
        LblTipoDescricao.Caption = "Limite de " + MascRet
    Else
        LblTipoDescricao.Caption = ""
        MsgBox "Tipo de Cliente Não Cadastrado ...", vbExclamation, "Atenção !!!"
        TxtTipo.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCartaoCom_GotFocus()
    TxtCartaoCom.SelStart = 0
    TxtCartaoCom.SelLength = Len(TxtCartaoCom)
    TxtCartaoCom.BackColor = &H80000016
End Sub
Private Sub TxtCartaoCom_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCartaoCom_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If Not (KeyAscii = Asc("L") Or KeyAscii = Asc("C")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCartaoCom_LostFocus()
    TxtCartaoCom.BackColor = &H80000005
End Sub
Private Sub TxtInclusao_GotFocus()
    If Opcao = "I" And (TxtInclusao = "" Or Val(TxtInclusao) = 0) Then
        TxtInclusao = CStr(TblWorkEmp("Data"))
    End If
    TxtInclusao.SelStart = 0
    TxtInclusao.SelLength = Len(TxtInclusao)
    TxtInclusao.BackColor = &H80000016
End Sub
Private Sub TxtInclusao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInclusao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInclusao_LostFocus()
    TxtInclusao.BackColor = &H80000005
    If Opção = "I" Then
        TxtInclusao = Date
    End If
    If Len(TxtInclusao) <> 0 Then
        Set Foco = FrmCadCliente.TxtInclusao
        MascTip = "##/##/####": MascCpo = TxtInclusao: Mascara: TxtInclusao = MascRet
    End If
End Sub
Private Sub TxtMotivo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtMotivo.SelStart = 0
    TxtMotivo.SelLength = Len(TxtMotivo)
    TxtMotivo.BackColor = &H80000016
End Sub
Private Sub TxtMotivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        Set Foco = Me.TxtMotivo
        FrmGridCobMotivoCC.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtMotivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMotivo_LostFocus()
    TxtMotivo.BackColor = &H80000005
    MensStatusBar ""
    If TxtMotivo = "" Then Exit Sub
    If Len(TxtMotivo) <> 0 Then
        MascTip = "###": MascCpo = TxtMotivo: Mascara: TxtMotivo = MascRet
        DescricaoMotivo
    Else
        LblMotivoDescricao.Caption = ""
        TxtMotivoObs = ""
        CmdOkEfetivar.SetFocus
    End If
End Sub
Private Sub DescricaoMotivo()
    If TxtMotivo = "" Then Exit Sub
    SQL = "SELECT * FROM CobMotivoCC WHERE Codigo = " + AspTip + TxtMotivo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblMotivoDescricao.Caption = TblCons("Nome") + vbCrLf + MNull(TblCons("Observacao"))
    Else
        LblMotivoDescricao.Caption = ""
        MsgBox "Motivo Não Cadastrado ...", vbExclamation, "Atenção !!!"
        TxtMotivo.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtMotivoObs_GotFocus()
    TxtMotivoObs.SelStart = 0
    TxtMotivoObs.SelLength = Len(TxtMotivoObs)
    TxtMotivoObs.BackColor = &H80000016
End Sub
Private Sub TxtMotivoObs_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtMotivoObs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdOkEfetivar.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMotivoObs_LostFocus()
    TxtMotivoObs.BackColor = &H80000005
End Sub
Private Function Rendas() As Double
Rendas = Val(TxtSalario) + Val(TxtSalarioConjuge) + Val(TxtVlrORendas)
MascTip = "999999999999#,##": MascCpo = Rendas: Mascara: LblSomaRendas = MascRet
End Function
Private Sub TestarCgcCpf()
    Open "F:\Integrado\" + CaminhoOracle + "\Tmp\CliDuplo.Txt" For Output As #1
    SQL = "SELECT Cartao, CgcCpf FROM CADCLIENTE ORDER BY CgcCpf , CARTAO "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Antes = ""
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If Antes = TblCons("CgcCpf") Then
            Print #1, TblCons("Cartao"); " "; TblCons("CgcCpf")
            SQL = "DELETE FROM CadCliente WHERE Cartao=" + AspTip + TblCons("Cartao") + AspTip
            AbreTabela.SqlSELECT (SQL)
        End If
        Antes = TblCons("CgcCpf")
        TblCons.MoveNext
    Wend
    Close #1
End Sub
Private Sub ConverteIntegrado()
    Me.Show
    On Error GoTo Erros
    Screen.MousePointer = vbHourglass
    Arquivo.BeginTrans
    Dim Cpo(99) As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Tabela = "CadCliente"
    Open "F:\Integrado\" + CaminhoOracle + "\Tmp\CadCli.TXT" For Input As #1
    Titulo = Me.Caption
    NCpo = 0
    While Not (EOF(1))
        Line Input #1, WW
        If Left(WW, 3) = "---" Then GoTo 100
        NCpo = NCpo + 1
        Cpo(NCpo) = Trim(Left(WW, 20))
        CpoMas(NCpo) = Trim(Mid(WW, 21))
    Wend
100
    While Not (EOF(1))
        For A = 1 To NCpo
            Line Input #1, CpoTxt(A)
            CpoTxt(A) = Replace(CpoTxt(A), "€", "Ç")
            For AA = 1 To Len(CpoTxt(A))
                CpoTxt(A) = Replace(CpoTxt(A), "  ", " ")
            Next AA
        Next A
        For A = 1 To NCpo
            For B = 1 To Len(CpoTxt(A))
                If Mid(CpoTxt(A), B, 1) = "'" Then Mid(CpoTxt(A), B, 1) = " "
                If Mid(CpoTxt(A), B, 1) = Chr(34) Then Mid(CpoTxt(A), B, 1) = " "
            Next B
        Next A
        SQL = "INSERT INTO CadCliente(" + Chr(13)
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
        SQL = Replace(SQL, "''", "NULL ")
        AbreTabela.SqlSELECT (SQL)
        On Error Resume Next
        On Error GoTo 0
        Me.Caption = Titulo + " Cliente : " + CpoTxt(1)
    Wend
    Close #1
    Arquivo.CommitTrans
    Screen.MousePointer = 0
    Me.Caption = Titulo
    Exit Sub
Erros:
    Arquivo.RollbackTrans
    Close #1
    MsgBox "Erro: " + Chr(13) + Err.Description, vbCritical, "Atenção !!!"
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub AjustarCgcCpf()
    SQL = "SELECT Cartao,CgcCpf, Cep,CepEmpresa FROM CadCliente ORDER BY Cartao "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        CepPadrao = TblCons("Cep"): VerCepPadrao
        If Not (IsNull(TblCons("CepEmpresa"))) Then CepPadrao = TblCons("CepEmpresa"): VerCepPadrao
        MascTip = "##############": MascCpo = TblCons("CgcCpf"): Mascara: CGCCPF = MascRet
        SQL = "UPDATE CadCliente SET CgcCpf=" + AspTip + MascRet + AspTip + " WHERE Cartao=" + AspTip + TblCons("Cartao") + AspTip
        AbreTabela.SqlSELECT (SQL)
        TblCons.MoveNext
        Me.Caption = TblCons("Cartao")
    Wend
    Set TblCons = Nothing
    End
End Sub

Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    ControlFormOk = False
    '****************************************************************************************************************************
    ServerOk = ""
    '****************************************************************************************************************************
    If ClienteNc <> "" Then
       FrmGridCobDocNc.TxtCartao = TxtCartao
       FrmGridCobDocNc.Show
       FrmGridCobDocNc.TxtCartao.SetFocus
    End If
End Sub
