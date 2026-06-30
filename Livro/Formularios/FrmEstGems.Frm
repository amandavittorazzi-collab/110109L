VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmEstGems 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   Caption         =   "Movimentação do Cadastro de Gems"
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
   Icon            =   "FrmEstGems.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   229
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
         NumButtons      =   18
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
            Key             =   "CmdPedido"
            Object.ToolTipText     =   "Importação de Pedidos"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdDuplicar"
            Object.ToolTipText     =   "Duplicação de Registros"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdEfetivar"
            Object.ToolTipText     =   "Efetivar e Desefetivar"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdReSize"
            Object.ToolTipText     =   "Formulário com Tecnologia Linner ReSizer"
            ImageIndex      =   14
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin Threed.SSFrame FraPrincipal 
      Height          =   5925
      Left            =   30
      TabIndex        =   228
      Top             =   390
      Width           =   11385
      _Version        =   65536
      _ExtentX        =   20082
      _ExtentY        =   10451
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
      Begin Threed.SSCommand CmdSalvar 
         Height          =   560
         Left            =   10140
         TabIndex        =   292
         ToolTipText     =   "Salvar sem Calcular"
         Top             =   4740
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   970
         _StockProps     =   78
         BevelWidth      =   1
         AutoSize        =   1
         Picture         =   "FrmEstGems.frx":08CA
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   560
         Left            =   10650
         TabIndex        =   87
         ToolTipText     =   "Efetivar"
         Top             =   4740
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   970
         _StockProps     =   78
         BevelWidth      =   1
         AutoSize        =   1
         Picture         =   "FrmEstGems.frx":11A4
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   180
         TabIndex        =   213
         Top             =   5350
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand CmdConferidoGeral 
         Height          =   360
         Left            =   5520
         TabIndex        =   221
         ToolTipText     =   "Calcular e Conferir Automaticamente"
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmEstGems.frx":1A7E
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4545
         Left            =   270
         TabIndex        =   0
         Top             =   150
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   8017
         _Version        =   393216
         Tabs            =   7
         TabsPerRow      =   7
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
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmEstGems.frx":1D98
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "LblBloqueio"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "FraCadastroPrincipal"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).ControlCount=   2
         TabCaption(1)   =   "Contábeis"
         TabPicture(1)   =   "FrmEstGems.frx":1DB4
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraContabil"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Produtos"
         TabPicture(2)   =   "FrmEstGems.frx":1DD0
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraProdutoPrincipal"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Aplicações"
         TabPicture(3)   =   "FrmEstGems.frx":1DEC
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraAplicacaoPrincipal"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Pagar"
         TabPicture(4)   =   "FrmEstGems.frx":1E08
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "FraPagarPrincipal"
         Tab(4).Control(0).Enabled=   0   'False
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "Fiscais"
         TabPicture(5)   =   "FrmEstGems.frx":1E24
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "FraFiscaisPrincipal"
         Tab(5).Control(0).Enabled=   0   'False
         Tab(5).Control(1)=   "LblObs2Fiscal"
         Tab(5).Control(1).Enabled=   0   'False
         Tab(5).Control(2)=   "LblObsFiscal"
         Tab(5).Control(2).Enabled=   0   'False
         Tab(5).ControlCount=   3
         TabCaption(6)   =   "Sped"
         TabPicture(6)   =   "FrmEstGems.frx":1E40
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "FraSped"
         Tab(6).Control(0).Enabled=   0   'False
         Tab(6).ControlCount=   1
         Begin VB.Frame FraSped 
            Height          =   4000
            Left            =   -74820
            TabIndex        =   202
            Top             =   390
            Width           =   10500
            Begin VB.TextBox TxtIndPgto 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3500
               MaxLength       =   1
               TabIndex        =   212
               Top             =   1950
               Width           =   405
            End
            Begin VB.TextBox TxtImportacaoNumero 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3500
               MaxLength       =   10
               TabIndex        =   206
               Top             =   1000
               Width           =   2295
            End
            Begin VB.TextBox TxtImportacao 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3500
               MaxLength       =   1
               TabIndex        =   204
               Top             =   700
               Width           =   405
            End
            Begin VB.TextBox TxtChaveNfe 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3500
               MaxLength       =   44
               TabIndex        =   208
               Top             =   1330
               Width           =   4035
            End
            Begin VB.TextBox TxtChaveCte 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3500
               MaxLength       =   44
               TabIndex        =   210
               Top             =   1650
               Width           =   4035
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "Ind.Pgto (0)A Vista (1)Prazo  (9)Sem Pgto:"
               Height          =   210
               Index           =   22
               Left            =   270
               TabIndex        =   211
               Top             =   1950
               Width           =   3060
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "Chave CtE :"
               Height          =   210
               Index           =   21
               Left            =   270
               TabIndex        =   209
               Top             =   1650
               Width           =   840
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "Chave NfE :"
               Height          =   210
               Index           =   20
               Left            =   270
               TabIndex        =   207
               Top             =   1330
               Width           =   855
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "Documento Importação :"
               Height          =   210
               Index           =   19
               Left            =   270
               TabIndex        =   205
               Top             =   1005
               Width           =   1740
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "Declaração (0)Normal (1)Simplificada:"
               Height          =   210
               Index           =   18
               Left            =   270
               TabIndex        =   203
               Top             =   700
               Width           =   2730
            End
         End
         Begin VB.Frame FraCadastroPrincipal 
            Height          =   3600
            Left            =   150
            TabIndex        =   1
            Tag             =   "TabSize"
            Top             =   870
            Width           =   10500
            Begin VB.TextBox TxtLocal 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1500
               MaxLength       =   5
               TabIndex        =   19
               Tag             =   "0"
               Top             =   2100
               Width           =   640
            End
            Begin VB.Frame FraTrocaRegistro 
               Height          =   885
               Left            =   8460
               TabIndex        =   285
               Tag             =   "0"
               Top             =   2100
               Visible         =   0   'False
               Width           =   1845
               Begin VB.TextBox TxtNovaEmpresa 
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
                  ForeColor       =   &H000000C0&
                  Height          =   285
                  Left            =   1350
                  MaxLength       =   2
                  TabIndex        =   288
                  Top             =   480
                  Width           =   420
               End
               Begin VB.Label LblGems 
                  AutoSize        =   -1  'True
                  Caption         =   "&Nova Empresa :"
                  ForeColor       =   &H000000C0&
                  Height          =   210
                  Index           =   16
                  Left            =   120
                  TabIndex        =   287
                  Top             =   480
                  Width           =   1140
               End
               Begin VB.Label LblGems 
                  Alignment       =   2  'Center
                  BackColor       =   &H8000000D&
                  Caption         =   "Trocar Empresa"
                  ForeColor       =   &H80000009&
                  Height          =   255
                  Index           =   15
                  Left            =   30
                  TabIndex        =   286
                  Top             =   120
                  Width           =   1785
               End
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1500
               MaxLength       =   16
               TabIndex        =   3
               Tag             =   "0"
               Top             =   500
               Width           =   1000
            End
            Begin VB.TextBox TxtEmpresa 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1500
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   7
               Tag             =   "0"
               Top             =   800
               Width           =   420
            End
            Begin VB.TextBox TxtTipoGems 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1500
               MaxLength       =   1
               TabIndex        =   10
               Tag             =   "0"
               Top             =   1140
               Width           =   250
            End
            Begin VB.TextBox TxtEmpresaEntrada 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1500
               MaxLength       =   2
               TabIndex        =   13
               Tag             =   "0"
               Top             =   1500
               Width           =   420
            End
            Begin VB.TextBox TxtEmpresaSaida 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1500
               MaxLength       =   2
               TabIndex        =   16
               Tag             =   "0"
               Top             =   1800
               Width           =   420
            End
            Begin VB.TextBox TxtPedido 
               Height          =   765
               Left            =   1500
               MaxLength       =   329
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   22
               Tag             =   "0"
               ToolTipText     =   "Quando houver mais que um pedido informe separado por / - Ex: 000001/00010"
               Top             =   2400
               Width           =   6420
            End
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   6720
               MaxLength       =   10
               TabIndex        =   5
               Tag             =   "0"
               Top             =   500
               Width           =   1200
            End
            Begin VB.TextBox TxtUsuarioCadastro 
               ForeColor       =   &H00000080&
               Height          =   315
               Left            =   1500
               Locked          =   -1  'True
               MaxLength       =   30
               TabIndex        =   24
               Tag             =   "0"
               Top             =   3200
               Width           =   3000
            End
            Begin VB.Frame FraOk 
               Height          =   1800
               Left            =   8460
               TabIndex        =   230
               Tag             =   "0"
               Top             =   200
               Width           =   1845
               Begin VB.TextBox TxtEstoqueFiscalOk 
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
                  Left            =   1500
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   242
                  ToolTipText     =   "A desetivação desta Gems  também desefetivará o estoque ..."
                  Top             =   1450
                  Width           =   270
               End
               Begin VB.TextBox TxtReceberOk 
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
                  Left            =   1500
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   240
                  ToolTipText     =   "A desetivação desta Gems  não desefetivará o Pagar so o mesmo já for pago."
                  Top             =   1190
                  Width           =   270
               End
               Begin VB.TextBox TxtPagarOk 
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
                  Left            =   1500
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   238
                  ToolTipText     =   "A desetivação desta Gems  não desefetivará o Pagar so o mesmo já for pago."
                  Top             =   930
                  Width           =   270
               End
               Begin VB.TextBox TxtEstoqueOk 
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
                  Left            =   1500
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   236
                  ToolTipText     =   "A desetivação desta Gems  também desefetivará o estoque ..."
                  Top             =   670
                  Width           =   270
               End
               Begin VB.TextBox TxtEtiquetaOk 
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
                  Left            =   1500
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   234
                  Top             =   410
                  Width           =   270
               End
               Begin VB.TextBox TxtConferidoOk 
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
                  Left            =   1500
                  Locked          =   -1  'True
                  MaxLength       =   1
                  TabIndex        =   232
                  Top             =   150
                  Width           =   270
               End
               Begin VB.Label LblGems 
                  AutoSize        =   -1  'True
                  Caption         =   "EST.FISCAL:"
                  Height          =   210
                  Index           =   14
                  Left            =   105
                  TabIndex        =   241
                  Top             =   1455
                  Width           =   915
               End
               Begin VB.Label LblGems 
                  AutoSize        =   -1  'True
                  Caption         =   "RECEBER  :"
                  Height          =   210
                  Index           =   13
                  Left            =   100
                  TabIndex        =   239
                  Top             =   1190
                  Width           =   825
               End
               Begin VB.Label LblGems 
                  AutoSize        =   -1  'True
                  Caption         =   "PAGAR       :"
                  Height          =   210
                  Index           =   12
                  Left            =   100
                  TabIndex        =   237
                  Top             =   930
                  Width           =   915
               End
               Begin VB.Label LblGems 
                  AutoSize        =   -1  'True
                  Caption         =   "ESTOQUES:"
                  Height          =   210
                  Index           =   11
                  Left            =   100
                  TabIndex        =   235
                  Top             =   670
                  Width           =   870
               End
               Begin VB.Label LblGems 
                  AutoSize        =   -1  'True
                  Caption         =   "ETQ/RELAT:"
                  Height          =   210
                  Index           =   10
                  Left            =   100
                  TabIndex        =   233
                  Top             =   410
                  Width           =   885
               End
               Begin VB.Label LblGems 
                  AutoSize        =   -1  'True
                  Caption         =   "CONFERIDO:"
                  Height          =   210
                  Index           =   9
                  Left            =   100
                  TabIndex        =   231
                  Top             =   150
                  Width           =   915
               End
            End
            Begin Threed.SSCommand CmdAjusteReg 
               Height          =   540
               Left            =   9850
               TabIndex        =   301
               ToolTipText     =   "Ajustar Registro Fiscal"
               Top             =   2980
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmEstGems.frx":1E5C
            End
            Begin Threed.SSCommand CmdDisplay 
               Height          =   540
               Left            =   9300
               TabIndex        =   300
               ToolTipText     =   "Mostrar Relatorio desta Gems"
               Top             =   2980
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmEstGems.frx":2736
            End
            Begin VB.Label LblLocalDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2150
               TabIndex        =   20
               Tag             =   "0"
               Top             =   2100
               Width           =   5780
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Local/Armazen.:"
               Height          =   210
               Index           =   5
               Left            =   270
               TabIndex        =   18
               Tag             =   "0"
               Top             =   2100
               Width           =   1185
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   210
               Index           =   0
               Left            =   270
               TabIndex        =   2
               Tag             =   "0"
               Top             =   495
               Width           =   690
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   210
               Index           =   1
               Left            =   270
               TabIndex        =   6
               Tag             =   "0"
               Top             =   795
               Width           =   720
            End
            Begin VB.Label LblEmpresaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   1925
               TabIndex        =   8
               Tag             =   "0"
               Top             =   800
               Width           =   6010
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo Gems :"
               Height          =   210
               Index           =   2
               Left            =   270
               TabIndex        =   9
               Tag             =   "0"
               Top             =   1140
               Width           =   855
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Empr.Entrada:"
               Height          =   210
               Index           =   3
               Left            =   270
               TabIndex        =   12
               Tag             =   "0"
               Top             =   1500
               Width           =   1005
            End
            Begin VB.Label LblEmpresaEntradaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   1925
               TabIndex        =   14
               Tag             =   "0"
               Top             =   1500
               Width           =   6010
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Empr.Saída :"
               Height          =   210
               Index           =   4
               Left            =   270
               TabIndex        =   15
               Tag             =   "0"
               Top             =   1800
               Width           =   900
            End
            Begin VB.Label LblEmpresaSaidaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   1925
               TabIndex        =   17
               Tag             =   "0"
               Top             =   1800
               Width           =   6010
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Pedidos :"
               Height          =   210
               Index           =   6
               Left            =   270
               TabIndex        =   21
               Tag             =   "0"
               Top             =   2400
               Width           =   660
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "&Data:"
               Height          =   210
               Index           =   8
               Left            =   6105
               TabIndex        =   4
               Tag             =   "0"
               Top             =   495
               Width           =   375
            End
            Begin VB.Label LblGems 
               AutoSize        =   -1  'True
               Caption         =   "Usuário :"
               Height          =   210
               Index           =   7
               Left            =   270
               TabIndex        =   23
               Tag             =   "0"
               Top             =   3195
               Width           =   645
            End
            Begin VB.Label LblGems 
               Caption         =   $"FrmEstGems.frx":2A50
               ForeColor       =   &H00000080&
               Height          =   450
               Index           =   17
               Left            =   1920
               TabIndex        =   11
               Tag             =   "0"
               Top             =   1080
               Width           =   6015
            End
         End
         Begin VB.Frame FraContabil 
            Height          =   4000
            Left            =   -74850
            TabIndex        =   25
            Tag             =   "TabSize"
            Top             =   400
            Width           =   10500
            Begin VB.CommandButton CmdGareGnre 
               Caption         =   "GARE / GNRE"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   8100
               TabIndex        =   318
               Top             =   3600
               Width           =   1305
            End
            Begin VB.Frame FraGare 
               Height          =   2655
               Left            =   9960
               TabIndex        =   308
               Top             =   3450
               Width           =   4125
               Begin VB.CheckBox ChkGareNaoCalc 
                  Enabled         =   0   'False
                  Height          =   315
                  Left            =   3600
                  TabIndex        =   317
                  ToolTipText     =   "NÃO Calcular GARE  Automaticamente"
                  Top             =   540
                  Width           =   165
               End
               Begin VB.TextBox TxtGnreValor 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   1500
                  MaxLength       =   16
                  TabIndex        =   310
                  ToolTipText     =   "A Pagar pelo Fornecedor"
                  Top             =   150
                  Width           =   1800
               End
               Begin VB.CommandButton CmdGnre 
                  Height          =   285
                  Left            =   3330
                  Picture         =   "FrmEstGems.frx":2AE7
                  Style           =   1  'Graphical
                  TabIndex        =   316
                  ToolTipText     =   "Calcular Gare ou Certificar o Calculo da GNRE"
                  Top             =   540
                  Width           =   255
               End
               Begin VB.TextBox TxtGnreData 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   1500
                  MaxLength       =   10
                  TabIndex        =   312
                  Tag             =   "0"
                  Top             =   960
                  Width           =   1200
               End
               Begin VB.TextBox TxtGareValor 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   1500
                  MaxLength       =   16
                  TabIndex        =   311
                  ToolTipText     =   "A Pagar na Data da Entrada da Nota Fiscal no Estado"
                  Top             =   540
                  Width           =   1800
               End
               Begin VB.TextBox TxtGarePagamento 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   1500
                  MaxLength       =   10
                  TabIndex        =   313
                  Tag             =   "0"
                  Top             =   1380
                  Width           =   1200
               End
               Begin VB.TextBox TxtGareDocumento 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   1500
                  MaxLength       =   14
                  TabIndex        =   314
                  Tag             =   "0"
                  Top             =   1800
                  Width           =   1800
               End
               Begin VB.TextBox TxtGareAutenticacao 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   1500
                  MaxLength       =   25
                  TabIndex        =   315
                  Tag             =   "0"
                  Top             =   2220
                  Width           =   2460
               End
               Begin VB.Label Label12 
                  Caption         =   $"FrmEstGems.frx":3071
                  Height          =   2400
                  Left            =   90
                  TabIndex        =   309
                  Tag             =   "1"
                  Top             =   180
                  Width           =   1065
               End
            End
            Begin VB.TextBox TxtDespDiversasTr 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4650
               MaxLength       =   16
               TabIndex        =   67
               Tag             =   "1"
               ToolTipText     =   "Despesas Acessórias,Financeiras e Outras que será jogado no Decreto 0126 como Tributado em 18%  na Aba Físcais"
               Top             =   2430
               Width           =   1920
            End
            Begin VB.Frame FraDesconto 
               Height          =   1785
               Left            =   10170
               TabIndex        =   276
               Tag             =   "1"
               Top             =   1950
               Width           =   10335
               Begin VB.TextBox TxtDescTipoValor 
                  Alignment       =   1  'Right Justify
                  Height          =   285
                  Left            =   7140
                  TabIndex        =   282
                  Top             =   1350
                  Width           =   1455
               End
               Begin VB.TextBox TxtDescTipo 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1650
                  MaxLength       =   3
                  TabIndex        =   279
                  Top             =   1350
                  Width           =   580
               End
               Begin VB.ListBox ListaDesconto 
                  BeginProperty Font 
                     Name            =   "Courier"
                     Size            =   12
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   780
                  Left            =   1620
                  Sorted          =   -1  'True
                  TabIndex        =   277
                  ToolTipText     =   "Duplo Click - Excluir o Item"
                  Top             =   180
                  Width           =   6945
               End
               Begin VB.Label Label3 
                  AutoSize        =   -1  'True
                  Caption         =   "&Valor :"
                  Height          =   195
                  Left            =   6570
                  TabIndex        =   281
                  Top             =   1350
                  Width           =   450
               End
               Begin VB.Label Label2 
                  AutoSize        =   -1  'True
                  Caption         =   "&Tipo Movimento:"
                  Height          =   195
                  Left            =   330
                  TabIndex        =   278
                  Top             =   1350
                  Width           =   1185
               End
               Begin VB.Label LblDescTipoDescricao 
                  BackColor       =   &H80000005&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   285
                  Left            =   2280
                  TabIndex        =   280
                  Top             =   1350
                  Width           =   4155
               End
            End
            Begin VB.TextBox TxtDespDiversas 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1470
               MaxLength       =   16
               TabIndex        =   75
               Tag             =   "1"
               ToolTipText     =   "Despesas Acessórias,Financeiras e Outras que será jogado no Decreto 0026 como Outras na Aba Físcais"
               Top             =   2760
               Width           =   1920
            End
            Begin VB.TextBox TxtAReceber 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7850
               MaxLength       =   16
               TabIndex        =   82
               ToolTipText     =   "Valor a ser descarregado no Contas a Receber em caso de Devoluções , Etc ..."
               Top             =   3270
               Width           =   1920
            End
            Begin VB.Frame Frame1 
               BorderStyle     =   0  'None
               Enabled         =   0   'False
               Height          =   315
               Left            =   9270
               TabIndex        =   302
               Top             =   180
               Width           =   1155
               Begin VB.CheckBox ChkIcms 
                  Caption         =   "Icms"
                  Height          =   285
                  Left            =   0
                  TabIndex        =   304
                  Top             =   0
                  Width           =   645
               End
               Begin VB.CheckBox ChkIpi 
                  Caption         =   "Ipi"
                  Height          =   285
                  Left            =   660
                  TabIndex        =   303
                  Top             =   0
                  Width           =   645
               End
            End
            Begin VB.CommandButton CmdDesconto 
               Height          =   285
               Left            =   9790
               Picture         =   "FrmEstGems.frx":310A
               Style           =   1  'Graphical
               TabIndex        =   88
               ToolTipText     =   "Detalhamento de Descontos"
               Top             =   2460
               Width           =   255
            End
            Begin VB.TextBox TxtDocumento 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1470
               MaxLength       =   9
               TabIndex        =   40
               Tag             =   "1"
               Top             =   1160
               Width           =   1020
            End
            Begin VB.TextBox TxtDocumentoEspecie 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   4365
               MaxLength       =   2
               TabIndex        =   44
               Tag             =   "1"
               ToolTipText     =   "Para Frete a pagar ao Transportador use CT - Conhecimento de Transporte [Decreto será 0026] e Informe o Valor em Seg.Frete"
               Top             =   1160
               Width           =   420
            End
            Begin VB.TextBox TxtDocumentoData 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   5350
               MaxLength       =   10
               TabIndex        =   46
               Tag             =   "1"
               Top             =   1160
               Width           =   1200
            End
            Begin VB.TextBox TxtDocumentoEmitente 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3375
               MaxLength       =   7
               TabIndex        =   28
               Tag             =   "1"
               Top             =   200
               Width           =   850
            End
            Begin VB.TextBox TxtDocumentoSerie 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   3015
               MaxLength       =   3
               TabIndex        =   42
               Tag             =   "1"
               Top             =   1160
               Width           =   580
            End
            Begin VB.TextBox TxtCfop 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7200
               MaxLength       =   4
               TabIndex        =   48
               Top             =   1160
               Width           =   580
            End
            Begin VB.TextBox TxtBaseIpi 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1470
               MaxLength       =   16
               TabIndex        =   51
               Tag             =   "1"
               Top             =   1480
               Width           =   1920
            End
            Begin VB.TextBox TxtIcms 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7850
               MaxLength       =   16
               TabIndex        =   61
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtSegFrete 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1470
               MaxLength       =   16
               TabIndex        =   63
               Tag             =   "1"
               ToolTipText     =   "Para Frete a pagar ao Transportador use CT - Conhecimento de Transporte na Espécie de Documento"
               Top             =   2120
               Width           =   1920
            End
            Begin VB.TextBox TxtDesconto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7850
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   71
               Top             =   2440
               Width           =   1920
            End
            Begin VB.TextBox TxtIpi 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7850
               MaxLength       =   16
               TabIndex        =   55
               Top             =   1480
               Width           =   1920
            End
            Begin VB.TextBox TxtBaseIcms 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1470
               MaxLength       =   16
               TabIndex        =   57
               Tag             =   "1"
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtValorContabil 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4650
               TabIndex        =   77
               Tag             =   "1"
               ToolTipText     =   "Informar para despesas ou demais valores contábeis"
               Top             =   2760
               Width           =   1920
            End
            Begin VB.TextBox TxtValorTotal 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7850
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   80
               ToolTipText     =   "Informar Valor Contabil  para despesas ou demais valores contábeis"
               Top             =   2950
               Width           =   1920
            End
            Begin VB.TextBox TxtObservacao 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   420
               Left            =   1470
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   84
               Tag             =   "1"
               Top             =   3080
               Width           =   5115
            End
            Begin VB.TextBox TxtIcmsSt 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4650
               MaxLength       =   16
               TabIndex        =   59
               Tag             =   "1"
               Top             =   1800
               Width           =   1920
            End
            Begin VB.TextBox TxtContabilCalcular 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   2250
               MaxLength       =   1
               TabIndex        =   86
               Tag             =   "1"
               Top             =   3600
               Width           =   270
            End
            Begin VB.TextBox TxtDespAces 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4650
               MaxLength       =   16
               TabIndex        =   65
               Tag             =   "1"
               Top             =   2120
               Width           =   1920
            End
            Begin VB.TextBox TxtDocumentoCnpjCpf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1470
               MaxLength       =   18
               TabIndex        =   27
               Tag             =   "1"
               Top             =   200
               Width           =   1900
            End
            Begin VB.TextBox TxtTipoMovimento 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1470
               MaxLength       =   3
               TabIndex        =   31
               Tag             =   "1"
               Top             =   520
               Width           =   580
            End
            Begin VB.TextBox TxtCf 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   7380
               MaxLength       =   7
               TabIndex        =   37
               Tag             =   "1"
               Top             =   520
               Width           =   870
            End
            Begin VB.TextBox TxtTipoMovimentoPg 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1470
               MaxLength       =   3
               TabIndex        =   34
               Tag             =   "1"
               ToolTipText     =   "Quando não informado no Tipo Mov.Entrada assumirá o do Emitente"
               Top             =   840
               Width           =   580
            End
            Begin VB.TextBox TxtDescontoProduto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1470
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   73
               Tag             =   "1"
               Top             =   2440
               Width           =   1920
            End
            Begin VB.TextBox TxtPautaFiscal 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   4650
               MaxLength       =   16
               TabIndex        =   53
               Tag             =   "1"
               ToolTipText     =   "Informar a Base de Calculo de Icms destacado na NF quando  Pauta Fiscal"
               Top             =   1480
               Width           =   1920
            End
            Begin Threed.SSCommand CmdProdutoIcms 
               Height          =   540
               Left            =   9900
               TabIndex        =   291
               ToolTipText     =   "AJUSTAR ICMS/IPI DOS PRODUTOS"
               Top             =   2980
               Width           =   540
               _Version        =   65536
               _ExtentX        =   952
               _ExtentY        =   952
               _StockProps     =   78
               Caption         =   "Icms"
               ForeColor       =   255
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BevelWidth      =   1
               Picture         =   "FrmEstGems.frx":39D4
            End
            Begin VB.TextBox TxtIcmsDevido 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7850
               MaxLength       =   16
               TabIndex        =   69
               ToolTipText     =   "Icms Devido para Empresa Simples e Micro-Empresas"
               Top             =   2120
               Width           =   1920
            End
            Begin VB.Label LblDespDiversasTr 
               AutoSize        =   -1  'True
               Caption         =   "&D.Acess.Trib.:"
               Height          =   210
               Left            =   3525
               TabIndex        =   66
               Tag             =   "1"
               Top             =   2430
               Width           =   1035
            End
            Begin VB.Label LblDespDiversas 
               AutoSize        =   -1  'True
               Caption         =   "&Outras Desp.:"
               Height          =   210
               Left            =   240
               TabIndex        =   74
               Top             =   2760
               Width           =   1005
            End
            Begin VB.Label LblDedutivelPagar 
               Alignment       =   2  'Center
               BackColor       =   &H000000FF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "VALOR DEDUTÍIVEL NO PAGAR : 123456.78"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   225
               Left            =   6780
               TabIndex        =   78
               Tag             =   "1"
               Top             =   2760
               Visible         =   0   'False
               Width           =   3225
            End
            Begin VB.Label LblIcmsDevido 
               AutoSize        =   -1  'True
               Caption         =   "&Icms Devido :"
               Height          =   210
               Left            =   6760
               TabIndex        =   68
               Tag             =   "1"
               Top             =   2120
               Width           =   960
            End
            Begin VB.Label LblCfopDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   7800
               TabIndex        =   49
               Tag             =   "1"
               Top             =   1160
               Width           =   2600
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               Caption         =   "Calcular Automaticamente :"
               Height          =   210
               Left            =   240
               TabIndex        =   85
               Tag             =   "1"
               Top             =   3600
               Width           =   1965
            End
            Begin VB.Label LblReceber 
               AutoSize        =   -1  'True
               Caption         =   "&Ctas.Receber:"
               Height          =   210
               Left            =   6760
               TabIndex        =   81
               Tag             =   "1"
               Top             =   3270
               Width           =   1035
            End
            Begin VB.Label LblPautaFiscal 
               AutoSize        =   -1  'True
               Caption         =   "&Pauta Fiscal:"
               Height          =   210
               Left            =   3525
               TabIndex        =   52
               Tag             =   "1"
               ToolTipText     =   "Informar a Base de Calculo de Icms destacado na NF quando  Pauta Fiscal"
               Top             =   1480
               Width           =   915
            End
            Begin VB.Label LblDescontoProduto 
               AutoSize        =   -1  'True
               Caption         =   "&Desc.Produto:"
               Height          =   210
               Left            =   240
               TabIndex        =   72
               Top             =   2440
               Width           =   1020
            End
            Begin VB.Label LblDocumento 
               AutoSize        =   -1  'True
               Caption         =   "&Documento :"
               Height          =   210
               Left            =   240
               TabIndex        =   39
               Top             =   1160
               Width           =   900
            End
            Begin VB.Label LblDocumentoEspecie 
               AutoSize        =   -1  'True
               Caption         =   "&Espécie:"
               Height          =   210
               Left            =   3675
               TabIndex        =   43
               Tag             =   "1"
               Top             =   1160
               Width           =   615
            End
            Begin VB.Label LblDocumentoData 
               AutoSize        =   -1  'True
               Caption         =   "&Data:"
               Height          =   210
               Left            =   4875
               TabIndex        =   45
               Tag             =   "1"
               Top             =   1160
               Width           =   375
            End
            Begin VB.Label LblDocumentoEmitente 
               AutoSize        =   -1  'True
               Caption         =   "&Cnpj/Cpf-Emit.:"
               Height          =   210
               Left            =   240
               TabIndex        =   26
               Top             =   200
               Width           =   1050
            End
            Begin VB.Label LblDocumentoEmitenteDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   4230
               TabIndex        =   29
               Tag             =   "1"
               Top             =   200
               Width           =   4845
            End
            Begin VB.Label LblDocumentoSerie 
               AutoSize        =   -1  'True
               Caption         =   "&Série:"
               Height          =   210
               Left            =   2565
               TabIndex        =   41
               Tag             =   "1"
               Top             =   1160
               Width           =   420
            End
            Begin VB.Label LblTipoMovimentoPg 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo Mov.Pgto:"
               Height          =   210
               Left            =   240
               TabIndex        =   33
               Top             =   840
               Width           =   1050
            End
            Begin VB.Label LblTipoMovimentoPgDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2070
               TabIndex        =   35
               Tag             =   "1"
               Top             =   840
               Width           =   4995
            End
            Begin VB.Label LblCFOP 
               AutoSize        =   -1  'True
               Caption         =   "&Cfop:"
               Height          =   210
               Left            =   6760
               TabIndex        =   47
               Top             =   1160
               Width           =   390
            End
            Begin VB.Label LblIpi 
               AutoSize        =   -1  'True
               Caption         =   "&Ipi   :"
               Height          =   210
               Left            =   6760
               TabIndex        =   54
               Tag             =   "1"
               Top             =   1480
               Width           =   330
            End
            Begin VB.Label LblIcms 
               AutoSize        =   -1  'True
               Caption         =   "&Icms:"
               Height          =   210
               Left            =   6760
               TabIndex        =   60
               Tag             =   "1"
               Top             =   1800
               Width           =   375
            End
            Begin VB.Label LblSegFrete 
               AutoSize        =   -1  'True
               Caption         =   "&Seguro e Frete :"
               Height          =   210
               Left            =   240
               TabIndex        =   62
               Top             =   2120
               Width           =   1170
            End
            Begin VB.Label LblDesconto 
               AutoSize        =   -1  'True
               Caption         =   "&Desconto:"
               Height          =   210
               Left            =   6760
               TabIndex        =   70
               Tag             =   "1"
               Top             =   2440
               Width           =   735
            End
            Begin VB.Label LblBaseIpi 
               AutoSize        =   -1  'True
               Caption         =   "&Base Ipi :"
               Height          =   210
               Left            =   240
               TabIndex        =   50
               Top             =   1480
               Width           =   660
            End
            Begin VB.Label LblBaseIcms 
               AutoSize        =   -1  'True
               Caption         =   "&Base Icms :"
               Height          =   210
               Left            =   240
               TabIndex        =   56
               Top             =   1800
               Width           =   840
            End
            Begin VB.Label LblValorContabil 
               AutoSize        =   -1  'True
               Caption         =   "&Vr.Tot.Contábil:"
               Height          =   210
               Left            =   3525
               TabIndex        =   76
               Tag             =   "1"
               Top             =   2760
               Width           =   1110
            End
            Begin VB.Label LblValorTotal 
               AutoSize        =   -1  'True
               Caption         =   "&Valor Liquido:"
               Height          =   210
               Left            =   6760
               TabIndex        =   79
               Tag             =   "1"
               Top             =   2950
               Width           =   990
            End
            Begin VB.Label LblObservacao 
               AutoSize        =   -1  'True
               Caption         =   "&Observação :"
               Height          =   210
               Left            =   240
               TabIndex        =   83
               Top             =   3100
               Width           =   990
            End
            Begin VB.Label LblIcmsSt 
               AutoSize        =   -1  'True
               Caption         =   "&Icms S.Trib.:"
               Height          =   210
               Left            =   3525
               TabIndex        =   58
               Tag             =   "1"
               Top             =   1800
               Width           =   885
            End
            Begin VB.Label LblDespAces 
               AutoSize        =   -1  'True
               Caption         =   "&Desp.Acess.:"
               Height          =   210
               Left            =   3525
               TabIndex        =   64
               Tag             =   "1"
               Top             =   2120
               Width           =   990
            End
            Begin VB.Label LblTipoMovimentoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   2070
               TabIndex        =   32
               Tag             =   "1"
               Top             =   520
               Width           =   4995
            End
            Begin VB.Label LblTipoMovimento 
               AutoSize        =   -1  'True
               Caption         =   "&Tipo Movimento:"
               Height          =   210
               Left            =   240
               TabIndex        =   30
               Top             =   520
               Width           =   1155
            End
            Begin VB.Label LblCFDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   570
               Left            =   8265
               TabIndex        =   38
               Tag             =   "1"
               Top             =   520
               Width           =   2145
            End
            Begin VB.Label LblCF 
               AutoSize        =   -1  'True
               Caption         =   "&CF:"
               Height          =   210
               Left            =   7095
               TabIndex        =   36
               Top             =   520
               Width           =   240
            End
         End
         Begin VB.Frame FraProdutoPrincipal 
            Caption         =   "FraProdutoPrincipal"
            Height          =   3600
            Left            =   -74850
            TabIndex        =   89
            Tag             =   "TabSize"
            Top             =   870
            Width           =   10500
            Begin VB.TextBox TxtIcmsBaseFonte 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1710
               MaxLength       =   16
               TabIndex        =   130
               Tag             =   "2"
               Top             =   3180
               Width           =   1600
            End
            Begin VB.Frame FraProduto 
               Caption         =   "FraProduto"
               Height          =   2800
               Left            =   100
               TabIndex        =   90
               Top             =   150
               Width           =   10300
               Begin VB.CheckBox ChkVinculo 
                  Caption         =   "Digitar pelo código do emitente ou  Similar"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00800080&
                  Height          =   210
                  Left            =   5580
                  TabIndex        =   297
                  Tag             =   "2"
                  Top             =   2550
                  Width           =   4605
               End
               Begin VB.Frame FraProdutoBase 
                  Caption         =   "FraProdutoBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   91
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraProdutoDados 
                     Caption         =   "                                                                                                                   FraProdutoDados"
                     Height          =   500
                     Left            =   180
                     TabIndex        =   97
                     Top             =   1500
                     Width           =   18000
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   22
                        Left            =   4020
                        Locked          =   -1  'True
                        TabIndex        =   120
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   21
                        Left            =   3840
                        TabIndex        =   119
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   18
                        Left            =   3300
                        TabIndex        =   116
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   17
                        Left            =   3120
                        TabIndex        =   115
                        Tag             =   "NoResize"
                        ToolTipText     =   "Informe a Base Correta ou %+Aliquota [ EX: %5  ou 5%]"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   19
                        Left            =   3480
                        TabIndex        =   117
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   20
                        Left            =   3660
                        TabIndex        =   118
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   0
                        Left            =   60
                        TabIndex        =   98
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   16
                        Left            =   2940
                        TabIndex        =   114
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   15
                        Left            =   2760
                        Locked          =   -1  'True
                        TabIndex        =   113
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   12
                        Left            =   2220
                        TabIndex        =   110
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   10
                        Left            =   1860
                        TabIndex        =   108
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   11
                        Left            =   2040
                        TabIndex        =   109
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   2
                        Left            =   420
                        Locked          =   -1  'True
                        TabIndex        =   100
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   1
                        Left            =   240
                        Locked          =   -1  'True
                        TabIndex        =   99
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   2  'Center
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   9
                        Left            =   1680
                        TabIndex        =   107
                        Tag             =   "NoResize"
                        ToolTipText     =   "(X) Produtos que receberá PROPORCIONAL  (I)  Produtos que receberá INDIVIDUAL"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   8
                        Left            =   1500
                        TabIndex        =   106
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   7
                        Left            =   1320
                        TabIndex        =   105
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   6
                        Left            =   1140
                        Locked          =   -1  'True
                        TabIndex        =   104
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   5
                        Left            =   960
                        TabIndex        =   103
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   4
                        Left            =   780
                        TabIndex        =   102
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   3
                        Left            =   600
                        TabIndex        =   101
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   13
                        Left            =   2400
                        TabIndex        =   111
                        Tag             =   "NoResize"
                        ToolTipText     =   "Informe a Base Correta ou %+Aliquota [ EX: %5  ou 5%]"
                        Top             =   0
                        Width           =   180
                     End
                     Begin VB.TextBox TxtGridProduto 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   315
                        Index           =   14
                        Left            =   2580
                        Locked          =   -1  'True
                        TabIndex        =   112
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   180
                     End
                     Begin Threed.SSCommand CmdProdutoIpi 
                        Height          =   290
                        Index           =   0
                        Left            =   4200
                        TabIndex        =   121
                        Tag             =   "NoResize"
                        ToolTipText     =   "Calcular Base de IPI"
                        Top             =   30
                        Width           =   285
                        _Version        =   65536
                        _ExtentX        =   503
                        _ExtentY        =   512
                        _StockProps     =   78
                        Caption         =   "Ipi"
                        ForeColor       =   192
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   6.75
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   1
                        Picture         =   "FrmEstGems.frx":39F0
                     End
                     Begin Threed.SSCommand CmdProdutoIpi 
                        Height          =   290
                        Index           =   1
                        Left            =   4500
                        TabIndex        =   122
                        Tag             =   "NoResize"
                        ToolTipText     =   "Ajustar Código da TIPI"
                        Top             =   30
                        Width           =   285
                        _Version        =   65536
                        _ExtentX        =   503
                        _ExtentY        =   512
                        _StockProps     =   78
                        Caption         =   "Tipi"
                        ForeColor       =   192
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   6.75
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   1
                        Picture         =   "FrmEstGems.frx":3A0C
                     End
                     Begin Threed.SSCommand CmdProdutoIpi 
                        Height          =   285
                        Index           =   2
                        Left            =   4800
                        TabIndex        =   123
                        Tag             =   "NoResize"
                        ToolTipText     =   "Verifificar o Cálculo do IPI"
                        Top             =   30
                        Width           =   285
                        _Version        =   65536
                        _ExtentX        =   503
                        _ExtentY        =   512
                        _StockProps     =   78
                        ForeColor       =   192
                        BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                           Name            =   "Arial"
                           Size            =   6.75
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        BevelWidth      =   1
                        Picture         =   "FrmEstGems.frx":3A28
                     End
                     Begin VB.Label LblProdutoInv 
                        Alignment       =   2  'Center
                        AutoSize        =   -1  'True
                        Caption         =   "Se quantidade for Zero e desejar custo-Informe no Total do Item"
                        BeginProperty Font 
                           Name            =   "Arial"
                           Size            =   6.75
                           Charset         =   0
                           Weight          =   400
                           Underline       =   0   'False
                           Italic          =   0   'False
                           Strikethrough   =   0   'False
                        EndProperty
                        ForeColor       =   &H000000FF&
                        Height          =   180
                        Left            =   5850
                        TabIndex        =   124
                        Top             =   300
                        Width           =   4065
                     End
                  End
                  Begin VB.Frame FraProdutoNavega 
                     Caption         =   "FraProdutoNavega"
                     Height          =   990
                     Left            =   180
                     TabIndex        =   92
                     Top             =   240
                     Width           =   15000
                     Begin MSDataGridLib.DataGrid DBGridProduto 
                        Bindings        =   "FrmEstGems.frx":3B82
                        Height          =   975
                        Left            =   120
                        TabIndex        =   127
                        Tag             =   "Grid"
                        Top             =   240
                        Width           =   26055
                        _ExtentX        =   45958
                        _ExtentY        =   1720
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
                        ColumnCount     =   23
                        BeginProperty Column00 
                           DataField       =   "PRODUTO"
                           Caption         =   "Codigo"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   0
                              Format          =   "0,000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   0
                           EndProperty
                        EndProperty
                        BeginProperty Column01 
                           DataField       =   "NOME"
                           Caption         =   "Decreto e  Nome"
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
                           DataField       =   "UNIDADE"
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
                        BeginProperty Column03 
                           DataField       =   "EMBALAGEM"
                           Caption         =   "Embalagem"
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
                        BeginProperty Column04 
                           DataField       =   "QUANTIDADE"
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
                        BeginProperty Column05 
                           DataField       =   "TOTAL"
                           Caption         =   "Total do Item"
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
                           DataField       =   "ICMS"
                           Caption         =   "% Icms"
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
                        BeginProperty Column07 
                           DataField       =   "SEGFRETE"
                           Caption         =   "Total Frete"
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
                           DataField       =   "DESPACES"
                           Caption         =   "Total Desp.Acess."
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
                           DataField       =   "DESCONTORAT"
                           Caption         =   "Desc"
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
                        BeginProperty Column10 
                           DataField       =   "DESCONTOPER"
                           Caption         =   "Desconto %"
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
                        BeginProperty Column11 
                           DataField       =   "DESCONTO"
                           Caption         =   "Total Desc."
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
                        BeginProperty Column12 
                           DataField       =   "IPI"
                           Caption         =   "Total Ipi"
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
                        BeginProperty Column13 
                           DataField       =   "BASEIPI"
                           Caption         =   "Base IPI"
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
                        BeginProperty Column14 
                           DataField       =   "BASEICMS"
                           Caption         =   "Base Icms"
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
                        BeginProperty Column15 
                           DataField       =   "REDUCAO"
                           Caption         =   "Red.Icms"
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
                           DataField       =   "CFOP"
                           Caption         =   "CFOP"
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
                        BeginProperty Column17 
                           DataField       =   "CST"
                           Caption         =   "CST"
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
                        BeginProperty Column18 
                           DataField       =   "BaseIcmsST"
                           Caption         =   "Base Icms ST"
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
                        BeginProperty Column19 
                           DataField       =   "ValorIcmsST"
                           Caption         =   "Valor Icms ST"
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
                        BeginProperty Column20 
                           DataField       =   "BaseSt"
                           Caption         =   "Base ST"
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
                        BeginProperty Column21 
                           DataField       =   "ValorST"
                           Caption         =   "Valor ST"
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
                        BeginProperty Column22 
                           DataField       =   "CUSTO"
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
                              ColumnWidth     =   4004,788
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   959,811
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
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
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   450,142
                           EndProperty
                           BeginProperty Column10 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   945,071
                           EndProperty
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   1
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column13 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column14 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1035,213
                           EndProperty
                           BeginProperty Column15 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   794,835
                           EndProperty
                           BeginProperty Column16 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   569,764
                           EndProperty
                           BeginProperty Column17 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   434,835
                           EndProperty
                           BeginProperty Column18 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column19 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column20 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column21 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column22 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                        EndProperty
                     End
                  End
               End
               Begin VB.Frame FraProdutoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   93
                  Top             =   2300
                  Width           =   1875
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   94
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   290
                     _Version        =   65536
                     _ExtentX        =   512
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   1
                     Picture         =   "FrmEstGems.frx":3B9C
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   95
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   290
                     _Version        =   65536
                     _ExtentX        =   512
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   1
                     Picture         =   "FrmEstGems.frx":3EB6
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   2
                     Left            =   600
                     TabIndex        =   96
                     ToolTipText     =   "AJUSTAR ICMS/IPI"
                     Top             =   0
                     Width           =   290
                     _Version        =   65536
                     _ExtentX        =   512
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "Icm"
                     ForeColor       =   192
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   6.75
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   1
                     Picture         =   "FrmEstGems.frx":4010
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   3
                     Left            =   1500
                     TabIndex        =   283
                     ToolTipText     =   "Marcar Desconto"
                     Top             =   0
                     Width           =   290
                     _Version        =   65536
                     _ExtentX        =   512
                     _ExtentY        =   529
                     _StockProps     =   78
                     Caption         =   "%"
                     ForeColor       =   192
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   9.75
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   -1  'True
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   1
                     Font3D          =   3
                     Picture         =   "FrmEstGems.frx":402C
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   4
                     Left            =   900
                     TabIndex        =   284
                     ToolTipText     =   "Classificar"
                     Top             =   0
                     Width           =   290
                     _Version        =   65536
                     _ExtentX        =   512
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   1
                     Picture         =   "FrmEstGems.frx":4048
                  End
                  Begin Threed.SSCommand CmdProduto 
                     Height          =   300
                     Index           =   5
                     Left            =   1200
                     TabIndex        =   299
                     ToolTipText     =   "COMPOSIÇÃO DO PRODUTO"
                     Top             =   0
                     Width           =   290
                     _Version        =   65536
                     _ExtentX        =   512
                     _ExtentY        =   529
                     _StockProps     =   78
                     ForeColor       =   255
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Small Fonts"
                        Size            =   6
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     BevelWidth      =   1
                     Picture         =   "FrmEstGems.frx":45E2
                  End
               End
               Begin VB.HScrollBar ScrollProduto 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2985
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   126
                  Top             =   2300
                  Value           =   100
                  Width           =   7020
               End
               Begin VB.TextBox TxtGridProdutoSeq 
                  Alignment       =   2  'Center
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   6.75
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000C0&
                  Height          =   285
                  Left            =   255
                  MaxLength       =   6
                  TabIndex        =   125
                  Tag             =   "2"
                  Top             =   2430
                  Width           =   735
               End
               Begin VB.CommandButton CmdProdutoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":4B7C
                  Style           =   1  'Graphical
                  TabIndex        =   263
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":5446
                  Style           =   1  'Graphical
                  TabIndex        =   262
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":5D10
                  Style           =   1  'Graphical
                  TabIndex        =   261
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdProdutoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":65DA
                  Style           =   1  'Graphical
                  TabIndex        =   260
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.Label LblSequencia 
                  AutoSize        =   -1  'True
                  Caption         =   "Sequência"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   6.75
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000C0&
                  Height          =   180
                  Left            =   300
                  TabIndex        =   243
                  Top             =   2280
                  Width           =   645
               End
            End
            Begin VB.TextBox TxtFreteAliquota 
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
               ForeColor       =   &H00000080&
               Height          =   285
               Left            =   4755
               MaxLength       =   2
               TabIndex        =   254
               Tag             =   "2"
               ToolTipText     =   "Colocar a  aliquota qdo Destacado na Nota ou no Conhecimento"
               Top             =   3260
               Width           =   620
            End
            Begin VB.TextBox TxtDescontoItem 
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
               Left            =   9105
               MaxLength       =   1
               TabIndex        =   258
               Tag             =   "2"
               ToolTipText     =   "Marcar com (X) se o Desconto for Rateado  ou (I)individual"
               Top             =   3260
               Width           =   315
            End
            Begin VB.TextBox TxtFreteItem 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   4755
               MaxLength       =   1
               TabIndex        =   248
               Tag             =   "2"
               Top             =   2960
               Width           =   320
            End
            Begin VB.TextBox TxtDespAcesItem 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   9105
               MaxLength       =   1
               TabIndex        =   252
               Tag             =   "2"
               ToolTipText     =   "Marcar com (X) se a Desp.Acess for Rateado  ou (I)individual"
               Top             =   2960
               Width           =   320
            End
            Begin VB.TextBox TxtDespAcesAliquota 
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
               ForeColor       =   &H00000080&
               Height          =   285
               Left            =   6345
               MaxLength       =   2
               TabIndex        =   256
               Tag             =   "2"
               ToolTipText     =   "Colocar aliquota quando a Desp.Acess. for Ttributada"
               Top             =   3260
               Width           =   620
            End
            Begin VB.TextBox TxtIcmsStProd 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   100
               MaxLength       =   16
               TabIndex        =   129
               Tag             =   "2"
               Top             =   3210
               Width           =   1600
            End
            Begin VB.TextBox TxtFreteNota 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6345
               MaxLength       =   1
               TabIndex        =   250
               Tag             =   "2"
               Top             =   2960
               Width           =   320
            End
            Begin Threed.SSCommand CmdZerar 
               Height          =   405
               Left            =   9570
               TabIndex        =   259
               ToolTipText     =   "Zerar Todos os Fretes/Desp.Acessorias e Descontos  quando desconto por item estiver [X]"
               Top             =   3090
               Width           =   405
               _Version        =   65536
               _ExtentX        =   706
               _ExtentY        =   706
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmEstGems.frx":6EA4
            End
            Begin Threed.SSCommand CmdCalcularRateio 
               Height          =   405
               Left            =   9990
               TabIndex        =   296
               ToolTipText     =   "Zerar Todos os Fretes/Desp.Acessorias e Descontos  quando desconto por item estiver [X]"
               Top             =   3090
               Width           =   405
               _Version        =   65536
               _ExtentX        =   706
               _ExtentY        =   706
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmEstGems.frx":743E
            End
            Begin VB.Label LblFreteAliquota 
               AutoSize        =   -1  'True
               Caption         =   "Aliquotas-Frete:"
               ForeColor       =   &H00404000&
               Height          =   210
               Left            =   3345
               TabIndex        =   253
               Top             =   3255
               Width           =   1155
            End
            Begin VB.Label LblDescontoItem 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               Caption         =   "Desconto por Item :"
               ForeColor       =   &H00000080&
               Height          =   210
               Left            =   7155
               TabIndex        =   257
               Top             =   3255
               Width           =   1425
            End
            Begin VB.Label LblFreteItem 
               AutoSize        =   -1  'True
               Caption         =   "Frete por Item :"
               Height          =   210
               Left            =   3345
               TabIndex        =   247
               Top             =   2955
               Width           =   1080
            End
            Begin VB.Label LblDespAcesItem 
               AutoSize        =   -1  'True
               Caption         =   "Desp.Acessoria por Item:"
               ForeColor       =   &H00000080&
               Height          =   210
               Left            =   7155
               TabIndex        =   251
               Top             =   2955
               Width           =   1830
            End
            Begin VB.Label LblDespAcesAliquota 
               AutoSize        =   -1  'True
               Caption         =   "Desp.Aces.:"
               ForeColor       =   &H00404000&
               Height          =   210
               Left            =   5400
               TabIndex        =   255
               Top             =   3255
               Width           =   900
            End
            Begin VB.Label LblTotalIcmsRetido 
               AutoSize        =   -1  'True
               Caption         =   "&Tot Icms Retido Subs.Trib      Icms Base Fonte"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   180
               Left            =   105
               TabIndex        =   128
               Top             =   3000
               Width           =   2985
            End
            Begin VB.Label LblFreteNota 
               AutoSize        =   -1  'True
               Caption         =   "Frete na NF:"
               Height          =   210
               Left            =   5400
               TabIndex        =   249
               Top             =   2955
               Width           =   885
            End
         End
         Begin VB.Frame FraAplicacaoPrincipal 
            Caption         =   "FraAplicacaoPrincipal"
            Height          =   3600
            Left            =   -74850
            TabIndex        =   131
            Tag             =   "TabSize"
            Top             =   870
            Width           =   10500
            Begin VB.TextBox TxtCCustoRat 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   100
               MaxLength       =   5
               TabIndex        =   148
               Tag             =   "1"
               Top             =   3210
               Width           =   580
            End
            Begin VB.TextBox TxtAplicacao 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   525
               Left            =   7380
               MaxLength       =   100
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   152
               Tag             =   "3"
               Top             =   2970
               Width           =   3000
            End
            Begin VB.Frame FraAplicacao 
               Caption         =   "FraAplicacao"
               Height          =   2800
               Left            =   100
               TabIndex        =   244
               Top             =   150
               Width           =   10300
               Begin VB.Frame FraAplicacaoBase 
                  Caption         =   "FraAplicacaoBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   132
                  Top             =   120
                  Width           =   9800
                  Begin VB.Frame FraAplicacaoNavega 
                     Caption         =   "FraAplicacaoNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   133
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridAplicacao 
                        Bindings        =   "FrmEstGems.frx":7758
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   146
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
                        ColumnCount     =   7
                        BeginProperty Column00 
                           DataField       =   "CCUSTO"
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
                           DataField       =   "NOME"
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
                           DataField       =   "TipoMovimento"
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
                        BeginProperty Column03 
                           DataField       =   "TipoMovimentoNome"
                           Caption         =   "Tipo de Movimento"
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
                           DataField       =   "Fator"
                           Caption         =   "Fator"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "0,00000"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column05 
                           DataField       =   "PERCENTUAL"
                           Caption         =   "     (%)"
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
                        BeginProperty Column06 
                           DataField       =   "VALOR"
                           Caption         =   "Valor"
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
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column01 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   2505,26
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   404,787
                           EndProperty
                           BeginProperty Column03 
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1814,74
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1695,118
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   900,284
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1244,976
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraAplicacaoDados 
                     Caption         =   "                                                                                           FraAplicacaoDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   137
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridAplicacao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   140
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridAplicacao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   660
                        Locked          =   -1  'True
                        TabIndex        =   139
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridAplicacao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1200
                        Locked          =   -1  'True
                        TabIndex        =   141
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridAplicacao 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   138
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridAplicacao 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1530
                        TabIndex        =   142
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridAplicacao 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Enabled         =   0   'False
                        Height          =   285
                        Index           =   5
                        Left            =   1830
                        Locked          =   -1  'True
                        TabIndex        =   143
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridAplicacao 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Enabled         =   0   'False
                        Height          =   285
                        Index           =   6
                        Left            =   2130
                        Locked          =   -1  'True
                        TabIndex        =   144
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                  End
               End
               Begin VB.Frame FraAplicacaoBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   134
                  Top             =   2300
                  Width           =   950
                  Begin Threed.SSCommand CmdAplicacao 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   135
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmEstGems.frx":7774
                  End
                  Begin Threed.SSCommand CmdAplicacao 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   136
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmEstGems.frx":7A8E
                  End
               End
               Begin VB.HScrollBar ScrollAplicacao 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   145
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
               Begin VB.CommandButton CmdAplicacaoLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":7BE8
                  Style           =   1  'Graphical
                  TabIndex        =   267
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdAplicacaoNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":84B2
                  Style           =   1  'Graphical
                  TabIndex        =   266
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdAplicacaoPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":8D7C
                  Style           =   1  'Graphical
                  TabIndex        =   265
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdAplicacaoFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":9646
                  Style           =   1  'Graphical
                  TabIndex        =   264
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
            Begin Threed.SSCommand CmdCCustoRat 
               Height          =   330
               Left            =   3240
               TabIndex        =   150
               ToolTipText     =   "Calcular Rateio Base Tabela"
               Top             =   3210
               Width           =   300
               _Version        =   65536
               _ExtentX        =   529
               _ExtentY        =   582
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmEstGems.frx":9F10
            End
            Begin VB.Label Label10 
               Caption         =   "Reg.Contabil :"
               ForeColor       =   &H000000C0&
               Height          =   210
               Left            =   3900
               TabIndex        =   306
               Top             =   2990
               Width           =   1035
            End
            Begin VB.Label LblRegContabil 
               Alignment       =   2  'Center
               BackColor       =   &H000000FF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Reg.Contabil : 000000000"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H0000FFFF&
               Height          =   285
               Left            =   3900
               TabIndex        =   305
               Top             =   3240
               Width           =   2730
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               Caption         =   "&Rateio:"
               Height          =   210
               Left            =   100
               TabIndex        =   147
               Top             =   2990
               Width           =   495
            End
            Begin VB.Label LblCCustoRatDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   750
               TabIndex        =   149
               Tag             =   "1"
               Top             =   3210
               Width           =   2400
            End
            Begin VB.Label LblAplicacao 
               AutoSize        =   -1  'True
               Caption         =   "&Obs:"
               Height          =   210
               Left            =   6960
               TabIndex        =   151
               Top             =   2940
               Width           =   345
            End
         End
         Begin VB.Frame FraPagarPrincipal 
            Caption         =   "FraPagarPrincipal"
            Height          =   3600
            Left            =   -74850
            TabIndex        =   153
            Tag             =   "TabSize"
            Top             =   870
            Width           =   10500
            Begin VB.TextBox TxtPrazo 
               Height          =   315
               Left            =   100
               MaxLength       =   1024
               TabIndex        =   173
               Tag             =   "4"
               Top             =   3210
               Width           =   4710
            End
            Begin VB.Frame FraPagar 
               Caption         =   "FraPagar"
               Height          =   2800
               Left            =   100
               TabIndex        =   154
               Top             =   150
               Width           =   10300
               Begin VB.HScrollBar ScrollPagar 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   168
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
               Begin VB.Frame FraPagarBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   157
                  Top             =   2300
                  Width           =   950
                  Begin Threed.SSCommand CmdPagar 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   158
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmEstGems.frx":A7EA
                  End
                  Begin Threed.SSCommand CmdPagar 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   159
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmEstGems.frx":AB04
                  End
               End
               Begin VB.Frame FraPagarBase 
                  Caption         =   "FraPagarBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   155
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraPagarNavega 
                     Caption         =   "FraPagarNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   156
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridPagar 
                        Bindings        =   "FrmEstGems.frx":AC5E
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   169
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
                        ColumnCount     =   7
                        BeginProperty Column00 
                           DataField       =   "ORDEM"
                           Caption         =   "Ordem"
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
                           DataField       =   "VENCIMENTO"
                           Caption         =   "Vencimento"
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
                           DataField       =   "PROGRAMACAO"
                           Caption         =   "Programação"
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
                        BeginProperty Column03 
                           DataField       =   "VALOR"
                           Caption         =   "Valor"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column04 
                           DataField       =   "DESCONTODATA"
                           Caption         =   "Desc.Data"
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
                        BeginProperty Column05 
                           DataField       =   "DESCONTOVALOR"
                           Caption         =   "Desc.Valor"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column06 
                           DataField       =   "EMPRESA"
                           Caption         =   "Empresa"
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
                              ColumnWidth     =   555,024
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1049,953
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1019,906
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1500,095
                           EndProperty
                           BeginProperty Column04 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1110,047
                           EndProperty
                           BeginProperty Column05 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                           EndProperty
                           BeginProperty Column06 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   689,953
                           EndProperty
                        EndProperty
                     End
                  End
                  Begin VB.Frame FraPagarDados 
                     Caption         =   "                                                                                           FraPagarDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   160
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridPagar 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   161
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridPagar 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1200
                        TabIndex        =   164
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridPagar 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   165
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridPagar 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   660
                        TabIndex        =   162
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridPagar 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   163
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridPagar 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1800
                        TabIndex        =   166
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridPagar 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2070
                        TabIndex        =   167
                        Tag             =   "NoResize"
                        ToolTipText     =   "Atenção !!! Empresa maior que 50 não vai para Fiscais"
                        Top             =   0
                        Width           =   315
                     End
                  End
               End
               Begin VB.CommandButton CmdPagarFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":AC76
                  Style           =   1  'Graphical
                  TabIndex        =   268
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPagarPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":B540
                  Style           =   1  'Graphical
                  TabIndex        =   269
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPagarNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":BE0A
                  Style           =   1  'Graphical
                  TabIndex        =   270
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdPagarLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":C6D4
                  Style           =   1  'Graphical
                  TabIndex        =   271
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
            End
            Begin VB.TextBox TxtPagarCalcular 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   6210
               MaxLength       =   1
               TabIndex        =   174
               Tag             =   "4"
               Top             =   3210
               Width           =   270
            End
            Begin Threed.SSCommand CmdCalcularPagar 
               Height          =   540
               Left            =   9850
               TabIndex        =   170
               ToolTipText     =   "Calcular Parcelas"
               Top             =   2980
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               BevelWidth      =   1
               AutoSize        =   1
               Picture         =   "FrmEstGems.frx":CF9E
            End
            Begin VB.Label LblPrazObs 
               BackColor       =   &H80000018&
               Caption         =   $"FrmEstGems.frx":D878
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FF0000&
               Height          =   495
               Left            =   6630
               TabIndex        =   295
               Tag             =   "0"
               Top             =   3000
               Width           =   3105
            End
            Begin VB.Label LblPrazo 
               AutoSize        =   -1  'True
               Caption         =   "&Prazo :"
               Height          =   210
               Left            =   100
               TabIndex        =   172
               Tag             =   "0"
               Top             =   2990
               Width           =   510
            End
            Begin VB.Label Label9 
               Caption         =   "Calcular   Automaticamente :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   5010
               TabIndex        =   171
               Top             =   3210
               Width           =   1245
            End
         End
         Begin VB.Frame FraFiscaisPrincipal 
            Caption         =   "FraFiscaisPrincipal"
            Height          =   3600
            Left            =   -74850
            TabIndex        =   245
            Tag             =   "TabSize"
            Top             =   870
            Width           =   10500
            Begin VB.TextBox TxtObservacaoFiscal 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   525
               Left            =   4380
               MaxLength       =   100
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   199
               Tag             =   "3"
               Top             =   3000
               Width           =   4560
            End
            Begin VB.TextBox TxtRegFiscal 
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
               ForeColor       =   &H000000C0&
               Height          =   315
               Left            =   9225
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   201
               Tag             =   "5"
               Top             =   3240
               Width           =   1170
            End
            Begin VB.TextBox TxtFiscaisCalcular 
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
               Left            =   2190
               MaxLength       =   1
               TabIndex        =   197
               Tag             =   "5"
               Top             =   3120
               Width           =   270
            End
            Begin VB.Frame FraFiscais 
               Caption         =   "FraFiscais"
               Height          =   2800
               Left            =   100
               TabIndex        =   175
               Top             =   150
               Width           =   10300
               Begin VB.CommandButton CmdFiscaisFirst 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":D933
                  Style           =   1  'Graphical
                  TabIndex        =   272
                  Top             =   500
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisPrevious 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":E1FD
                  Style           =   1  'Graphical
                  TabIndex        =   273
                  Top             =   800
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisNext 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":EAC7
                  Style           =   1  'Graphical
                  TabIndex        =   274
                  Top             =   1100
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.CommandButton CmdFiscaisLast 
                  Height          =   300
                  Left            =   100
                  Picture         =   "FrmEstGems.frx":F391
                  Style           =   1  'Graphical
                  TabIndex        =   275
                  Top             =   1400
                  UseMaskColor    =   -1  'True
                  Width           =   300
               End
               Begin VB.HScrollBar ScrollFiscais 
                  Height          =   255
                  LargeChange     =   1100
                  Left            =   2130
                  Max             =   6010
                  Min             =   60
                  SmallChange     =   600
                  TabIndex        =   194
                  Top             =   2340
                  Value           =   100
                  Width           =   7995
               End
               Begin VB.Frame FraFiscaisBotao 
                  Height          =   400
                  Left            =   1000
                  TabIndex        =   178
                  Top             =   2300
                  Width           =   950
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   55
                     Left            =   0
                     TabIndex        =   246
                     Top             =   5800
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmEstGems.frx":FC5B
                  End
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   1
                     Left            =   300
                     TabIndex        =   180
                     ToolTipText     =   "Excluir"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmEstGems.frx":FF75
                  End
                  Begin Threed.SSCommand CmdFiscais 
                     Height          =   300
                     Index           =   0
                     Left            =   0
                     TabIndex        =   179
                     ToolTipText     =   "Incluir/Alterar"
                     Top             =   0
                     Width           =   300
                     _Version        =   65536
                     _ExtentX        =   529
                     _ExtentY        =   529
                     _StockProps     =   78
                     BevelWidth      =   0
                     Picture         =   "FrmEstGems.frx":100CF
                  End
               End
               Begin VB.Frame FraFiscaisBase 
                  Caption         =   "FraFiscaisBase"
                  Height          =   2100
                  Left            =   500
                  TabIndex        =   176
                  Top             =   120
                  Width           =   9600
                  Begin VB.Frame FraFiscaisDados 
                     Caption         =   "                                                                                           FraFiscaisDados"
                     Height          =   500
                     Left            =   200
                     TabIndex        =   181
                     Top             =   1500
                     Width           =   13300
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   11
                        Left            =   3630
                        TabIndex        =   193
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   10
                        Left            =   3300
                        TabIndex        =   192
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   9
                        Left            =   2970
                        TabIndex        =   191
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   7
                        Left            =   2370
                        TabIndex        =   189
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   8
                        Left            =   2640
                        TabIndex        =   190
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   0
                        Left            =   360
                        TabIndex        =   182
                        Tag             =   "NoResize"
                        ToolTipText     =   "Para Lançamento de Despesas Lançar o Valor em Outras ou Isento no caso de ME"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   3
                        Left            =   1200
                        TabIndex        =   185
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   4
                        Left            =   1500
                        TabIndex        =   186
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   1
                        Left            =   660
                        TabIndex        =   183
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   2
                        Left            =   930
                        TabIndex        =   184
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   5
                        Left            =   1800
                        TabIndex        =   187
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   280
                     End
                     Begin VB.TextBox TxtGridFiscais 
                        Alignment       =   1  'Right Justify
                        BackColor       =   &H80000018&
                        Height          =   285
                        Index           =   6
                        Left            =   2070
                        TabIndex        =   188
                        Tag             =   "NoResize"
                        Top             =   0
                        Width           =   315
                     End
                  End
                  Begin VB.Frame FraFiscaisNavega 
                     Caption         =   "FraFiscaisNavega"
                     Height          =   1250
                     Left            =   150
                     TabIndex        =   177
                     Top             =   150
                     Width           =   13300
                     Begin MSDataGridLib.DataGrid DBGridFiscais 
                        Bindings        =   "FrmEstGems.frx":103E9
                        Height          =   1420
                        Left            =   100
                        TabIndex        =   195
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
                        ColumnCount     =   13
                        BeginProperty Column00 
                           DataField       =   "TIPOMOVIMENTO"
                           Caption         =   "TpMov"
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
                           DataField       =   "CFOP"
                           Caption         =   "CFOP"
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
                           DataField       =   "ALIQUOTA"
                           Caption         =   "Aliquota"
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
                        BeginProperty Column03 
                           DataField       =   "DECRETO"
                           Caption         =   "Decreto"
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
                           DataField       =   "ICMSBASE"
                           Caption         =   "ICMS-Base"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column05 
                           DataField       =   "ICMSST"
                           Caption         =   "ICMS-S.TRIB"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column06 
                           DataField       =   "ICMSISENTO"
                           Caption         =   "ICMS-Isento"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column07 
                           DataField       =   "ICMSOUTRAS"
                           Caption         =   "ICMS-Outras"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column08 
                           DataField       =   "IPIBASE"
                           Caption         =   "IPI-Base"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column09 
                           DataField       =   "IPIISENTO"
                           Caption         =   "IPI-Isento"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column10 
                           DataField       =   "IPIOUTRAS"
                           Caption         =   "IPI-Outras"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column11 
                           DataField       =   "IPICREDITO"
                           Caption         =   "IPI-Valor"
                           BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                              Type            =   1
                              Format          =   "#.##0,00"
                              HaveTrueFalseNull=   0
                              FirstDayOfWeek  =   0
                              FirstWeekOfYear =   0
                              LCID            =   1046
                              SubFormatType   =   1
                           EndProperty
                        EndProperty
                        BeginProperty Column12 
                           DataField       =   "VRCONTABIL"
                           Caption         =   "Vr.Contabil"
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
                              ColumnWidth     =   615,118
                           EndProperty
                           BeginProperty Column01 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   599,811
                           EndProperty
                           BeginProperty Column02 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   645,165
                           EndProperty
                           BeginProperty Column03 
                              Alignment       =   2
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   645,165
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
                           BeginProperty Column11 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                           BeginProperty Column12 
                              Alignment       =   1
                              ColumnAllowSizing=   0   'False
                              ColumnWidth     =   1094,74
                           EndProperty
                        EndProperty
                     End
                  End
               End
            End
            Begin VB.Label LblObservacaoFiscall 
               AutoSize        =   -1  'True
               Caption         =   "Obs:"
               Height          =   210
               Left            =   3870
               TabIndex        =   198
               Top             =   3030
               Width           =   345
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "Calcular Automaticamente :"
               Height          =   210
               Left            =   150
               TabIndex        =   196
               Top             =   3150
               Width           =   1965
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Registro Fiscal "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   225
               Left            =   9225
               TabIndex        =   200
               Tag             =   "5"
               Top             =   3000
               Width           =   1170
            End
         End
         Begin VB.Label LblObs2Fiscal 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFF00&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   -74910
            TabIndex        =   298
            Top             =   600
            Visible         =   0   'False
            Width           =   10755
         End
         Begin VB.Label LblObsFiscal 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   -74910
            TabIndex        =   290
            Top             =   330
            Visible         =   0   'False
            Width           =   10755
         End
         Begin VB.Label LblBloqueio 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "TODOS OS ACESSOS E ALTERAÇÕES DESTE REGISTRO ESTÃO BLOQUEADOS-NÃO ACEITARÁ MANUTENÇÃO"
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
            Height          =   285
            Left            =   150
            TabIndex        =   289
            Top             =   510
            Width           =   10500
         End
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   300
         TabIndex        =   214
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmEstGems.frx":10403
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   660
         TabIndex        =   215
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmEstGems.frx":10B55
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   1020
         TabIndex        =   216
         Top             =   5400
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4080
         TabIndex        =   217
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmEstGems.frx":112A7
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4440
         TabIndex        =   218
         Top             =   5400
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmEstGems.frx":119F9
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4800
         TabIndex        =   219
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmEstGems.frx":1214B
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6315
         TabIndex        =   222
         Top             =   5370
         Width           =   1000
      End
      Begin VB.OptionButton OptEmitente 
         Caption         =   "Emitente"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   7425
         TabIndex        =   224
         Top             =   5370
         Width           =   1800
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   150
         Top             =   5400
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
               Picture         =   "FrmEstGems.frx":126E5
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":12A01
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":12D1D
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":13039
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":13915
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":13C31
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":14085
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":144D9
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":147F5
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":14B0F
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":14E29
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":15143
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":1545D
               Key             =   ""
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmEstGems.frx":15D37
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.OptionButton OptEmitenteIncompleta 
         Caption         =   "Sem Documto Emitente"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   9315
         TabIndex        =   226
         Top             =   5370
         Width           =   1800
      End
      Begin VB.OptionButton OptRegistroIncompleta 
         Caption         =   "Sem Documto Registro"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   7425
         TabIndex        =   225
         Top             =   5580
         Width           =   1800
      End
      Begin VB.OptionButton OptPedido 
         Caption         =   "Pedido"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6315
         TabIndex        =   223
         Top             =   5580
         Width           =   1000
      End
      Begin VB.OptionButton OptNaoConferido 
         Caption         =   "Não Conferidos"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   9315
         TabIndex        =   227
         Top             =   5580
         Width           =   1800
      End
      Begin Threed.SSCommand CmdConferido 
         Height          =   360
         Left            =   5160
         TabIndex        =   220
         ToolTipText     =   "Calcular e Conferir"
         Top             =   5400
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmEstGems.frx":16611
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11010
         Top             =   5550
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
      Begin Threed.SSCommand CmdCalcular 
         Height          =   560
         Left            =   240
         TabIndex        =   294
         ToolTipText     =   "Calculo Geral"
         Top             =   4740
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   970
         _StockProps     =   78
         BevelWidth      =   1
         AutoSize        =   1
         Picture         =   "FrmEstGems.frx":1676B
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H00C00000&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   300
         Index           =   1
         Left            =   240
         TabIndex        =   307
         Top             =   5010
         Width           =   10935
      End
      Begin VB.Image ConferidoImgSim 
         Height          =   240
         Left            =   30
         Picture         =   "FrmEstGems.frx":17045
         Top             =   5490
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Image ConferidoImgNao 
         Height          =   240
         Left            =   30
         Picture         =   "FrmEstGems.frx":1718F
         Top             =   5220
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   280
         Index           =   0
         Left            =   240
         TabIndex        =   293
         Top             =   4740
         Width           =   10935
      End
   End
End
Attribute VB_Name = "FrmEstGems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim AjustarFiscaisOk As Boolean
Dim AliquotaIpi As Double
Dim AlteradoCalculoOk As Boolean
Dim AplicacaoObrigatoria As Boolean
Dim AplicacaoOk As Boolean
Dim BaseIpi As Double
Dim BloqCompra As Boolean
Dim BotaoGravarOk As Boolean
Dim BotaoReSize As Boolean
Dim CalcularConferir As Boolean
Dim CalculoAutomatico As Boolean
Dim CalculoTotal As Boolean
Dim CfopSt As String
Dim CnpjEmitente As String
Dim CnpjEmitenteBase As String
Dim CnpjEmpresa As String
Dim ColunaProdutoSel As String
Dim ComerOk As Boolean
Dim ComplementoPreco As Boolean
Dim CreditoIcms As String
Dim CreditoIpi As String
Dim CustoFinal As String
Dim DataEntrada As String
Dim Dba As Boolean
Dim EmpresaAlmox As String
Dim EmpresaBasica As String
Dim EspecieMovimentoEntrada As Boolean
Dim Fisco As Boolean
Dim FornecedorAnterior As String
Dim ObsFiscal(4) As String
Dim Opcao As String
Dim Pagar As Boolean
Dim PagarObrigatorio As Boolean
Dim Receber As Boolean
Dim Registro As String
Dim SalvarArquivo As Boolean
Dim SalvarArquivoOk As String
Dim SalvarArquivoOkDesc As String
Dim TblEstGems As Recordset
Dim TblEstGemsAux As Recordset
Dim TestaGnreOk As Double
Dim TipoContabil As Boolean
Dim TipoFornecedor As String
Dim TipoFornecedorLivro As Boolean
Dim TipoFornecedorSimples As String
Dim TipoMovimentoEntrada As Boolean
Dim TotalDescDupl As Double
Dim VerificacaoContabil As Boolean
'*********************************************************************************************************************************
Private ToolTip As cTooltip
'*********************************************************************************************************************************
'************************************************** GRID *************************************************************************
'*********************************************************************************************************************************
Dim WithEvents TblGridEstGemsPagar As Recordset
Attribute TblGridEstGemsPagar.VB_VarHelpID = -1
Dim WithEvents TblGridEstGemsFiscais As Recordset
Attribute TblGridEstGemsFiscais.VB_VarHelpID = -1
Dim WithEvents TblGridEstGemsItem As Recordset
Attribute TblGridEstGemsItem.VB_VarHelpID = -1
Dim WithEvents TblGridEstGemsAplicacao As Recordset
Attribute TblGridEstGemsAplicacao.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    If Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        LblTiposGemsDescricao = LblTiposGemsDescricao + " Entrada"
    End If
    '****************************************************************************************************************************
    CmdAjusteReg.Visible = False
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Fisco = False: Dba = False
    If InStr(Nome, "(DBA)") <> 0 Then Fisco = True: Dba = True
    If InStr(Nome, "(ADM)") <> 0 Then Fisco = True
    If InStr(Nome, "(FISCO)") <> 0 Then Fisco = True
    CmdConferidoGeral.Visible = False
    If Fisco = True Then CmdAjusteReg.Visible = True
    '****************************************************************************************************************************
    If Flag51 = True And TblWorkEmp("Empresa") <= "50" Then
        EmpresaBasica = MFormat(TblWorkEmp("Empresa") + 50, "##")
    Else
        EmpresaBasica = TblWorkEmp("Empresa")
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* ESTGEMSPAGAR *****************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "EstGemsPagarTmp"
    IndiceTmp = "Ordem"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridEstGemsPagar = New Recordset
    '****************************************************************************************************************************
    '********************************************* ESTGEMSFISCAIS ***************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "EstGemsFiscaisTmp"
    IndiceTmp = "TipoMovimento,Cfop,Aliquota,Decreto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridEstGemsFiscais = New Recordset
    '****************************************************************************************************************************
    '********************************************* ESTGEMSAPLICACAO *************************************************************
    '****************************************************************************************************************************
    TabelaTmp = "EstGemsAplicacaoTmp"
    IndiceTmp = "CCusto,TipoMovimento"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridEstGemsAplicacao = New Recordset
    '****************************************************************************************************************************
    '********************************************* TBLGRIDESTGEMSITEM ***********************************************************
    '****************************************************************************************************************************
    TabelaTmp = "EstGemsItemTmp"
    IndiceTmp = "Produto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '****************************************************************************************************************************
    Set TblGridEstGemsItem = New Recordset
    '****************************************************************************************************************************
    ReSizePosition Me
    Ativa_Botao
    Me.Show
    PosicionarGrid
    TabNavegacao.Tab = Cadastro
    FraDesconto.Visible = False
    FraDesconto.Left = 180
    FraDesconto.Top = 1200
    'AjusteCalculo
    AjustarFiscaisOk = False
    'AjustarFiscaisOk = True
    AjustarFiscais
    'SosGems
    TabNavegacao.Tab = 0
    VerificacaoContabil = False
    If Transfer = "CONTABIL" Or Transfer = "PAGARAUTOK" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&OK"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
        TlbOpcoes.Visible = False
        VerificacaoContabil = True
    End If
    SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        CnpjCpo = ""
        For A = 1 To Len(TblCons("Cnpj"))
            If Mid(TblCons("Cnpj"), A, 1) >= "0" And Mid(TblCons("Cnpj"), A, 1) <= "9" Then
                CnpjCpo = CnpjCpo + Mid(TblCons("Cnpj"), A, 1)
            End If
        Next A
    End If
    CnpjEmpresa = Mid(Right("0000000000000000" + CnpjCpo, 14), 1, 7)
    '****************************************************************************************************************************
    SQL = "SELECT EmpresaAlmox FROM CompraAlmoxSet"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    EmpresaAlmox = TblCons("EmpresaAlmox")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM ESTTIPOGEMS"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 8 Then
        Dim Cpo(8)
        Cpo(1) = "ENTRADA/COMPRAS"
        Cpo(2) = "TRANSFERENCIAS"
        Cpo(3) = "ENTRADAS DIVERSAS"
        Cpo(4) = "SAIDAS DIVERSAS"
        Cpo(5) = "INVENTARIO"
        Cpo(6) = "DEVOLUCÕES/DESPESA"
        Cpo(7) = "SAIDAS/FATURAMENTO"
        Cpo(8) = "SAIDAS/VENDAS"
        For A = 1 To 8
            SqlUpdate = "UPDATE  EstTipoGems SET Descricao = " + MSqlStr(Cpo(A)) + " WHERE Codigo = " + MSqlStr(CStr(A))
            SqlInsert = "INSERT INTO EstTipoGems (Codigo,Descricao) VALUES (" + MSqlStr(CStr(A)) + "," + MSqlStr(Cpo(A)) + ")"
            Call PSqlUpDate(SqlUpdate, SqlInsert)
        Next A
    End If
    Set TblCons = Nothing
    'AjustarNumeracaoNf
    '****************************************************************************************************************************
    '********************************************* TOOLTIPMULTIPLAS LINHAS ******************************************************
    '****************************************************************************************************************************
    Dim ToolTipFont As New StdFont
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    Dim Ms As String
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 600                                                                            'IN PIXELS
        .VisibleTime = 10000                                                                       'IN MILLISECONDS,2000 = 2 SECONDS
        .DelayTime = 500                                                                           'IN MILLISECONDS
        '************************************************************************************************************************
        '***************************************** TXTFRETEITEM *****************************************************************
        '************************************************************************************************************************
        Ms = "Marcar com (X) se o FRETE for Anexo a Nota Fiscal e Rateado para todos os Items." + vbCrLf + vbCrLf
        Ms = Ms + "Deixar em Branco se o FRETE for Anexo a Nota Fiscal mas NÃO será" + vbCrLf
        Ms = Ms + "rateado proporcionalmente pelo valor dos produtos." + vbCrLf + vbCrLf
        Ms = Ms + "QUANDO O VALOR DO FRETE NÃO FOR DISTRIUBUIDO NOS PRODUTOS" + vbCrLf
        Ms = Ms + "[*] CLICK NO DEDINHO AO LADO DO DESCONTO POR ITEM." + vbCrLf
        .AddControl TxtFreteItem, Ms
        '************************************************************************************************************************
        Ms = "Marcar  com (X) se o FRETE for EMBUTIDO (A PAGAR) a Nota Fiscal." + vbCrLf + vbCrLf
        Ms = Ms + "Marcar  com (X) se a GEMS for Conhecimento de Transporte (Espécie Doc = CT)" + vbCrLf + vbCrLf
        Ms = Ms + "O DECRETO será colocado automáticamento no código número : 0026."
        .AddControl TxtFreteNota, Ms
        '************************************************************************************************************************
        Ms = "1-Compras/Entradas/Bonificações e Demais Entradas com Alterações de Custos de Estoques ou Físcais ..." + vbCrLf
        Ms = Ms + "2-Transferências entre empresas do mesmo CNPJ ..." + vbCrLf
        Ms = Ms + "3-Devoluções de Clientes , Entradas com Apenas Ajuste Físico de Estoques ..." + vbCrLf
        Ms = Ms + "4-Baixas de Almoxarifados , Saídas com Apenas Ajuste Físico de Estoques ..." + vbCrLf
        Ms = Ms + "5-Inventário Físico e Financeiro de Estoques ..." + vbCrLf
        Ms = Ms + "6-Devoluções a Fornecedores com Base nas Notas Fiscais de Saídas Emitidas no Faturamento ..." + vbCrLf
        Ms = Ms + "7-Saídas de Vendas Base Faturamento ou Venda de ECF ..." + vbCrLf
        Ms = Ms + "8-Ajustes de Estoques de Acordo com Mercadorias de Faturamento ou Venda de ECF (Modelo 3)..." + vbCrLf + vbCrLf
        Ms = Ms + "Devoluções que o Cliente Emitiu uma Nota Fiscal deverá ser Lançado na Opção 1  ..." + vbCrLf
        .AddControl TxtTipoGems, Ms
    End With
    '****************************************************************************************************************************
    'ToolTip.Destroy - NO FORM UNLOAD
    '****************************************************************************************************************************
     ReSizePosition Me
    '****************************************************************************************************************************
     If UCase(Transfer) = UCase("CalcularConferir") Then
        CalcularConferir = True
        AjustarTransferencia
     End If
    '****************************************************************************************************************************
    FraGare.Left = 6330
    FraGare.Top = 900
    FraGare.Visible = False
    '****************************************************************************************************************************
End Sub
Private Sub Form_Resize()
    If ReSizeTest(Me) = False Then Exit Sub
    ReSizeControl Me
    ReSizeForm Me
    If BotaoReSize = True Then
        CmdDisplay.Visible = True
        CmdSalvar.Visible = True
        CmdCalcular.Visible = True
        If IntegracaoTerceiros = True Then CmdCalcular.Visible = False
        CmdOkEfetivar.Visible = True
    End If
    If IntegracaoTerceiros = True Then CmdCalcular.Visible = False
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    ReSizeFormMouseMove Me
End Sub
Private Sub FraPrincipal_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
    ReSizeFormMouseMove Me
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub AjustarTransferencia()
    SQL = "SELECT Registro FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Empresa IN (" + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(Right(MFormat(TblWorkEmp("Empresa") + 50, "###"), 2)) + ")" + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   TipoGems = " + MSqlStr("2") + Chr(13)
    SQL = SQL + " AND   ConferidoOK IS NULL"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    If Not (TblEstGems.EOF) Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0
        DoEvents
        TblEstGems.MoveFirst
        While Not (TblEstGems.EOF)
            TxtRegistro = TblEstGems("Registro")
            Ler_Tabela
            TxtConferidoOk = "X"
            CalculoAutomatico = False
            Calcular
            DisplayProduto
            CalcularPagar
            AplicacaoOk = False
            CalcularAplicacao
            Gravar_Tabela
            TblEstGems.MoveNext
       Wend
    End If
    Set TblEstGems = Nothing
    Limpa_Campos
    Desativa_Campos
    'Unload Me
End Sub
Private Sub Ativa_Botao()
    If VerificacaoContabil = True Then Exit Sub
    '****************************************************************************************************************************
    'HELP
    '****************************************************************************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
    If Not (ArquivExiste(Arq)) Then
        TlbOpcoes.Buttons(15).Visible = False
        TlbOpcoes.Buttons(16).Visible = False
    End If
    '****************************************************************************************************************************
    '********************************************* FISCAIS **********************************************************************
    '****************************************************************************************************************************
    If EmpresaBasica > "50" Then
        FraFiscaisPrincipal.Visible = False
    End If
    Screen.MousePointer = 0
    Limpa_Campos
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    CmdConferido.Visible = False
    CmdDisplay.Visible = False
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    TlbOpcoes.Buttons(12).Enabled = True
    TlbOpcoes.Buttons(14).Enabled = True
    '****************************************************************************************************************************
    TlbOpcoes.Buttons(1).Visible = False
    TlbOpcoes.Buttons(2).Visible = False
    TlbOpcoes.Buttons(3).Visible = False
    TlbOpcoes.Buttons(4).Visible = False
    TlbOpcoes.Buttons(5).Visible = False
    TlbOpcoes.Buttons(6).Visible = False
    TlbOpcoes.Buttons(7).Visible = False
    TlbOpcoes.Buttons(9).Visible = False
    TlbOpcoes.Buttons(11).Visible = False
    TlbOpcoes.Buttons(12).Visible = False
    TlbOpcoes.Buttons(14).Visible = False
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
    OptRegistro.Value = False
    OptPedido.Value = False
    OptEmitente.Value = False
    OptRegistro.Visible = False
    OptPedido.Visible = False
    OptEmitente.Visible = False
    OptRegistroIncompleta.Value = False
    OptRegistroIncompleta.Visible = False
    OptEmitenteIncompleta.Value = False
    OptEmitenteIncompleta.Visible = False
    OptNaoConferido.Value = False
    OptNaoConferido.Visible = False
    CmdConferidoGeral.Visible = False
    Desativa_Campos
    TabNavegacao.Tab = 0
    '****************************************************************************************************************************
    '********************************************* BOTOES ***********************************************************************
    '****************************************************************************************************************************
    Dim Botao(20)
    Dim BotaoOk(20)
    Dim BotaoMax
    Botao(1) = "Inclusão":           BotaoOk(1) = 1
    Botao(2) = "Exclusão":           BotaoOk(2) = 2
    Botao(3) = "Alteração":          BotaoOk(3) = 3
    Botao(4) = "Verificar":          BotaoOk(4) = 4
    Botao(5) = "Consultar":          BotaoOk(5) = 5
    Botao(6) = "Grid de Consulta":   BotaoOk(6) = 6
    Botao(7) = "Listagens":          BotaoOk(7) = 7
    Botao(8) = "Recebimento":        BotaoOk(8) = 8
    Botao(9) = "Duplicação":         BotaoOk(9) = 9
    Botao(10) = "Efetivações":       BotaoOk(10) = 10
    '****************************************************************************************************************************
    BotaoMax = "10"
    '****************************************************************************************************************************
    '********************************************* ADICIONAR BOTOES *************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + AspTip + UCase("ESTGEMS") + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + MSqlStr(BotaoMax)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuBotao WHERE Programa= " + AspTip + UCase("ESTGEMS") + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + UCase(EstGems) + " ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuBotao WHERE Programa= " + AspTip + UCase("ESTGEMS") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(BotaoMax)
            SQL = "INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + AspTip + UCase("ESTGEMS") + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + AspTip + Botao(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left(String(Val(BotaoMax), "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + UCase("EstGems") + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + UCase("EstGems") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If IntegracaoTerceiros = False Then
        If Mid(TblCons("BotaoAcesso"), 1, 1) = "X" Then TlbOpcoes.Buttons(1).Visible = True
        If Mid(TblCons("BotaoAcesso"), 2, 1) = "X" Then TlbOpcoes.Buttons(2).Visible = True
        If Mid(TblCons("BotaoAcesso"), 3, 1) = "X" Then TlbOpcoes.Buttons(3).Visible = True
        If Mid(TblCons("BotaoAcesso"), 4, 1) = "X" Then TlbOpcoes.Buttons(4).Visible = True
        If Mid(TblCons("BotaoAcesso"), 5, 1) = "X" Then TlbOpcoes.Buttons(5).Visible = True
        If Mid(TblCons("BotaoAcesso"), 6, 1) = "X" Then TlbOpcoes.Buttons(6).Visible = True
        If Mid(TblCons("BotaoAcesso"), 7, 1) = "X" Then TlbOpcoes.Buttons(7).Visible = True
        If Mid(TblCons("BotaoAcesso"), 8, 1) = "X" Then TlbOpcoes.Buttons(9).Visible = True
        If Mid(TblCons("BotaoAcesso"), 9, 1) = "X" Then TlbOpcoes.Buttons(11).Visible = True
        If Mid(TblCons("BotaoAcesso"), 10, 1) = "X" Then TlbOpcoes.Buttons(12).Visible = True
    Else
        If Mid(TblCons("BotaoAcesso"), 4, 1) = "X" Then TlbOpcoes.Buttons(4).Visible = True
    End If
    TlbOpcoes.Buttons(14).Visible = True
    '****************************************************************************************************************************
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "Livro\Livro.vbp")) Then
        If IntegracaoTerceiros = True Then
            For A = 1 To 12
                If A = 4 Then A = 5
                TlbOpcoes.Buttons(A).Visible = False
            Next A
        End If
    End If
    '****************************************************************************************************************************
    CmdAtualizar.Visible = False
    CmdDisplay.Visible = False
    CmdSalvar.Visible = False
    CmdCalcular.Visible = False
    CmdOkEfetivar.Visible = False
    BotaoReSize = False
    '****************************************************************************************************************************
    If Flag51 = True Then TlbOpcoes.Buttons(8).Visible = False: TlbOpcoes.Buttons(9).Visible = False: TlbOpcoes.Buttons(10).Visible = False
    '****************************************************************************************************************************
    DoEvents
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
    TlbOpcoes.Buttons(12).Enabled = False
    TlbOpcoes.Buttons(14).Enabled = False
    CmdDisplay.Visible = True
    Ativa_Campos
    Limpa_Campos
    TabNavegacao.Tab = 0
End Sub
Private Sub Ativa_Campos()
    '****************************************************************************************************************************
    '********************************************* PASTAS ***********************************************************************
    '****************************************************************************************************************************
    Dim Pasta(20)
    Dim PastaOk(20) As Boolean
    Dim PastaMax
    '****************************************************************************************************************************
    Pasta(1) = "Cadastro":            PastaOk(1) = True
    Pasta(2) = "Contábeis":           PastaOk(2) = True
    Pasta(3) = "Produtos":            PastaOk(3) = True
    Pasta(4) = "Aplicações":          PastaOk(4) = True
    Pasta(5) = "Pagar":               PastaOk(5) = True
    Pasta(6) = "Fiscais":             PastaOk(6) = True
    '****************************************************************************************************************************
    PastaMax = "06"
    '****************************************************************************************************************************
    '********************************************* ADICIONAR PASTAS *************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuPasta WHERE Programa= " + AspTip + UCase("ESTGEMS") + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Pasta = " + AspTip + PastaMax + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = "DELETE MnuPasta WHERE Programa= " + AspTip + UCase("ESTGEMS") + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS AS PASTAS" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + UCase(EstGems) + " ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuPasta WHERE Programa= " + AspTip + UCase("ESTGEMS") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(PastaMax)
            SQL = "INSERT INTO MnuPasta(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Pasta , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + "VALUES( " + Chr(13)
            SQL = SQL + AspTip + UCase("ESTGEMS") + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + AspTip + Pasta(A) + AspTip + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " PastaAcesso = " + AspTip + Left(String(Val(PastaMax), "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + UCase("ESTGEMS") + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT PastaAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + UCase("ESTGEMS") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(PastaMax)
        If Mid(TblCons("PastaAcesso"), A, 1) <> "X" Then PastaOk(A) = False
    Next A
    '****************************************************************************************************************************
    TxtRegistro.Enabled = True
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    If PastaOk(1) = True Then
        If Opcao = "M" Then
            TxtConferidoOk.Enabled = True
            TxtEtiquetaOk.Enabled = True
            TxtEstoqueOk.Enabled = True
            TxtEstoqueFiscalOk.Enabled = True
            TxtPagarOk.Enabled = True
            TxtReceberOk.Enabled = True
            TxtNovaEmpresa.Enabled = True
            Exit Sub
        End If
        TxtData.Enabled = True
        TxtPrazo.Enabled = True
        TxtEmpresa.Enabled = True
        TxtTipoGems.Enabled = True
        TxtEmpresaEntrada.Enabled = True
        TxtEmpresaSaida.Enabled = True
        TxtLocal.Enabled = True
        TxtPedido.Enabled = True
        TxtUsuarioCadastro.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* CONTABIL 2 *******************************************************************
    '****************************************************************************************************************************
    If PastaOk(2) = True Then
        TxtDocumento.Enabled = True
        TxtDocumentoSerie.Enabled = True
        TxtDocumentoEspecie.Enabled = True
        TxtDocumentoData.Enabled = True
        TxtCfop.Enabled = True
        TxtDocumentoEmitente.Enabled = True
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then TxtDocumentoEmitente.Locked = True
        TxtDocumentoCnpjCpf.Enabled = True
        TxtTipoMovimento.Enabled = True
        TxtTipoMovimentoPg.Enabled = True
        TxtCf.Enabled = True
        TxtIpi.Enabled = True
        TxtIcms.Enabled = True
        TxtIcmsDevido.Enabled = True
        TxtIcmsSt.Enabled = True
        TxtSegFrete.Enabled = True
        TxtDespAces.Enabled = True
        TxtDesconto.Enabled = True: CmdDesconto.Enabled = True
        TxtDescontoProduto.Enabled = True
        TxtDespDiversas.Enabled = True
        TxtDespDiversasTr.Enabled = True
        TxtPautaFiscal.Enabled = True
        TxtAReceber.Enabled = True
        TxtBaseIpi.Enabled = True
        TxtBaseIcms.Enabled = True
        TxtValorContabil.Enabled = True
        TxtValorTotal.Enabled = True
        TxtObservacao.Enabled = True
        TxtContabilCalcular.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* GAREGNRE  ********************************************************************
    '****************************************************************************************************************************
    TxtGnreValor.Enabled = True
    TxtGareValor.Enabled = True
    TxtGnreData.Enabled = True
    TxtGarePagamento.Enabled = True
    TxtGareDocumento.Enabled = True
    TxtGareAutenticacao.Enabled = True
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If PastaOk(3) = True Then
        TxtIcmsBaseFonte.Enabled = True
        FraProduto.Enabled = True
        TxtFreteItem.Enabled = True
        TxtFreteNota.Enabled = True
        TxtFreteAliquota.Enabled = True
        TxtDespAcesItem.Enabled = True
        TxtDespAcesAliquota.Enabled = True
        TxtDescontoItem.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4 ******************************************************************
    '****************************************************************************************************************************
    If PastaOk(4) = True Then
        FraAplicacao.Enabled = True
        TxtAplicacao.Enabled = True
        TxtCCustoRat.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* PAGAR 5 **********************************************************************
    '****************************************************************************************************************************
    If PastaOk(5) = True Then
        FraPagar.Enabled = True
        TxtPagarCalcular.Enabled = True
    End If
    '****************************************************************************************************************************
    '********************************************* FISCAIS 6 ********************************************************************
    '****************************************************************************************************************************
   If PastaOk(6) = True And EmpresaBasica <= "50" Then
        FraFiscais.Enabled = True
        TxtFiscaisCalcular.Enabled = True
        TxtObservacaoFiscal.Enabled = True
        TxtRegFiscal.Enabled = True
    End If
    '****************************************************************************************************************************
    If Fisco = True Then
       ChkGareNaoCalc.Enabled = True
    End If
    '****************************************************************************************************************************
    If EmpresaBasica > "50" Then
        ChkGareNaoCalc.Enabled = False
        ChkGareNaoCalc.Value = 1
    End If
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    TxtData.Enabled = False
    TxtPrazo.Enabled = False
    TxtEmpresa.Enabled = False
    TxtTipoGems.Enabled = False
    TxtEmpresaEntrada.Enabled = False
    TxtEmpresaSaida.Enabled = False
    TxtLocal.Enabled = False
    TxtPedido.Enabled = False
    TxtUsuarioCadastro.Enabled = False
    TxtConferidoOk.Enabled = False
    TxtEtiquetaOk.Enabled = False
    TxtEstoqueOk.Enabled = False
    TxtEstoqueFiscalOk.Enabled = False
    TxtPagarOk.Enabled = False
    TxtReceberOk.Enabled = False
    TxtNovaEmpresa.Enabled = False
    '****************************************************************************************************************************
    '********************************************* CONTABIL 2 *******************************************************************
    '****************************************************************************************************************************
    TxtDocumento.Enabled = False
    TxtDocumentoSerie.Enabled = False
    TxtDocumentoEspecie.Enabled = False
    TxtDocumentoData.Enabled = False
    TxtCfop.Enabled = False
    TxtDocumentoEmitente.Enabled = False
    TxtDocumentoCnpjCpf.Enabled = False
    TxtTipoMovimento.Enabled = False
    TxtTipoMovimentoPg.Enabled = False
    TxtCf.Enabled = False
    TxtIpi.Enabled = False
    TxtIcms.Enabled = False
    TxtIcmsDevido.Enabled = False
    TxtIcmsSt.Enabled = False
    TxtSegFrete.Enabled = False
    TxtDespAces.Enabled = False
    TxtDesconto.Enabled = False: CmdDesconto.Enabled = False
    TxtDescontoProduto.Enabled = False
    TxtDespDiversas.Enabled = False
    TxtDespDiversasTr.Enabled = False
    TxtPautaFiscal.Enabled = False
    TxtAReceber.Enabled = False
    TxtBaseIpi.Enabled = False
    TxtBaseIcms.Enabled = False
    TxtValorContabil.Enabled = False
    TxtValorTotal.Enabled = False
    TxtObservacao.Enabled = False
    TxtContabilCalcular.Enabled = False
    '****************************************************************************************************************************
    '********************************************* GAREGNRE  ********************************************************************
    '****************************************************************************************************************************
    TxtGnreValor.Enabled = False
    TxtGareValor.Enabled = False
    TxtGnreData.Enabled = False
    TxtGarePagamento.Enabled = False
    TxtGareDocumento.Enabled = False
    TxtGareAutenticacao.Enabled = False
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    TxtIcmsBaseFonte.Enabled = False
    FraProduto.Enabled = False
    TxtFreteItem.Enabled = False
    TxtFreteNota.Enabled = False
    TxtFreteAliquota.Enabled = False
    TxtDespAcesItem.Enabled = False
    TxtDespAcesAliquota.Enabled = False
    TxtDescontoItem.Enabled = False
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4 ******************************************************************
    '****************************************************************************************************************************
    FraAplicacao.Enabled = False
    TxtAplicacao.Enabled = False
    TxtCCustoRat.Enabled = False
    '****************************************************************************************************************************
    '********************************************* PAGAR 5 **********************************************************************
    '****************************************************************************************************************************
    FraPagar.Enabled = False
    TxtPagarCalcular.Enabled = False
    '****************************************************************************************************************************
    '********************************************* FISCAIS 6 ********************************************************************
    '****************************************************************************************************************************
    FraFiscais.Enabled = False
    TxtFiscaisCalcular.Enabled = False
    TxtObservacaoFiscal.Enabled = False
    TxtRegFiscal.Enabled = False
    ChkGareNaoCalc.Enabled = False
End Sub
Private Sub Ler_Tabela()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    AlteradoCalculoOk = False
    On Error GoTo 1000
    SQL = "SELECT * FROM EstGems WHERE Registro = " + MSqlStr(TblEstGems("Registro"))
    Set TblEstGemsAux = AbreTabela.SqlSELECT(SQL)
    On Error GoTo 0
    '****************************************************************************************************************************
    '********************************************* SPED *************************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("Importacao"))) Then TxtImportacao = TblEstGemsAux("Importacao") Else TxtImportacao = ""
    If Not (IsNull(TblEstGemsAux("ImportacaoNumero"))) Then TxtImportacaoNumero = TblEstGemsAux("ImportacaoNumero") Else TxtImportacaoNumero = ""
    If Not (IsNull(TblEstGemsAux("ChaveNfe"))) Then TxtChaveNfe = TblEstGemsAux("ChaveNfe") Else TxtChaveNfe = ""
    If Not (IsNull(TblEstGemsAux("ChaveCte"))) Then TxtChaveCte = TblEstGemsAux("ChaveCte") Else TxtChaveCte = ""
    If Not (IsNull(TblEstGemsAux("IndPgto"))) Then TxtIndPgto = TblEstGemsAux("IndPgto") Else TxtIndPgto = ""
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("BloqueioFinal"))) Then LblBloqueio.Visible = True
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("Registro"))) Then TxtRegistro = TblEstGemsAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblEstGemsAux("Data"))) Then TxtData = TblEstGemsAux("Data") Else TxtData = ""
    DataEntrada = TxtData
    If Not (IsNull(TblEstGemsAux("Prazo"))) Then TxtPrazo = TblEstGemsAux("Prazo") Else TxtPrazo = ""
    If Not (IsNull(TblEstGemsAux("Empresa"))) Then TxtEmpresa = TblEstGemsAux("Empresa") Else TxtEmpresa = ""
    If Not (IsNull(TblEstGemsAux("TipoGems"))) Then TxtTipoGems = TblEstGemsAux("TipoGems") Else TxtTipoGems = ""
    If Not (IsNull(TblEstGemsAux("EmpresaEntrada"))) Then TxtEmpresaEntrada = TblEstGemsAux("EmpresaEntrada") Else TxtEmpresaEntrada = ""
    If Not (IsNull(TblEstGemsAux("EmpresaSaida"))) Then TxtEmpresaSaida = TblEstGemsAux("EmpresaSaida") Else TxtEmpresaSaida = ""
    If Not (IsNull(TblEstGemsAux("Local"))) Then TxtLocal = TblEstGemsAux("Local") Else TxtLocal = ""
    If Not (IsNull(TblEstGemsAux("Pedido"))) Then TxtPedido = TblEstGemsAux("Pedido") Else TxtPedido = ""
    If Not (IsNull(TblEstGemsAux("UsuarioCadastro"))) Then TxtUsuarioCadastro = TblEstGemsAux("UsuarioCadastro") Else TxtUsuarioCadastro = ""
    If Not (IsNull(TblEstGemsAux("ConferidoOk"))) Then TxtConferidoOk = TblEstGemsAux("ConferidoOk") Else TxtConferidoOk = ""
    If Not (IsNull(TblEstGemsAux("EtiquetaOk"))) Then TxtEtiquetaOk = TblEstGemsAux("EtiquetaOk") Else TxtEtiquetaOk = ""
    If Not (IsNull(TblEstGemsAux("EstoqueOk"))) Then TxtEstoqueOk = TblEstGemsAux("EstoqueOk") Else TxtEstoqueOk = ""
    If Not (IsNull(TblEstGemsAux("EstoqueFiscalOk"))) Then TxtEstoqueFiscalOk = TblEstGemsAux("EstoqueFiscalOk") Else TxtEstoqueFiscalOk = ""
    If Not (IsNull(TblEstGemsAux("PagarOk"))) Then TxtPagarOk = TblEstGemsAux("PagarOk") Else TxtPagarOk = ""
    If Not (IsNull(TblEstGemsAux("ReceberOk"))) Then TxtReceberOk = TblEstGemsAux("ReceberOk") Else TxtReceberOk = ""
    TxtNovaEmpresa = TxtEmpresa
    DescricaoEmpresa
    DescricaoEmpresaEntrada
    DescricaoEmpresaSaida
    DescricaoLocal
    '****************************************************************************************************************************
    If TxtEstoqueOk = "X" And EmpresaFixa <> "00" Then FraCadastroPrincipal.Enabled = False
    '****************************************************************************************************************************
    TxtConferidoOk.Locked = False: If TxtConferidoOk = "" Then TxtConferidoOk.Locked = True
    TxtEtiquetaOk.Locked = False: If TxtEtiquetaOk = "" Then TxtEtiquetaOk.Locked = True
    TxtEstoqueOk.Locked = False: If TxtEstoqueOk = "" Then TxtEstoqueOk.Locked = True
    TxtEstoqueFiscalOk.Locked = False: If TxtEstoqueFiscalOk = "" Then TxtEstoqueFiscalOk.Locked = True
    TxtPagarOk.Locked = False: If TxtPagarOk = "" Then TxtPagarOk.Locked = True
    TxtReceberOk.Locked = False: If TxtReceberOk = "" Then TxtReceberOk.Locked = True
    '****************************************************************************************************************************
    '********************************************* CONTABIL 2 *******************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("Documento"))) Then TxtDocumento = TblEstGemsAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblEstGemsAux("DocumentoSerie"))) Then TxtDocumentoSerie = TblEstGemsAux("DocumentoSerie") Else TxtDocumentoSerie = ""
    If Not (IsNull(TblEstGemsAux("DocumentoEspecie"))) Then TxtDocumentoEspecie = TblEstGemsAux("DocumentoEspecie") Else TxtDocumentoEspecie = ""
    If Not (IsNull(TblEstGemsAux("DocumentoData"))) Then TxtDocumentoData = TblEstGemsAux("DocumentoData") Else TxtDocumentoData = ""
    If Not (IsNull(TblEstGemsAux("DocumentoEmitente"))) Then TxtDocumentoEmitente = TblEstGemsAux("DocumentoEmitente") Else TxtDocumentoEmitente = ""
    If Not (IsNull(TblEstGemsAux("DocumentoCnpjCpf"))) Then TxtDocumentoCnpjCpf = TblEstGemsAux("DocumentoCnpjCpf") Else TxtDocumentoCnpjCpf = ""
    CnpjEmitenteBase = TxtDocumentoCnpjCpf
    If Not (IsNull(TblEstGemsAux("Cfop"))) Then TxtCfop = TblEstGemsAux("Cfop") Else TxtCfop = ""
    If Not (IsNull(TblEstGemsAux("TipoMovimento"))) Then TxtTipoMovimento = TblEstGemsAux("TipoMovimento") Else TxtTipoMovimento = ""
    If Not (IsNull(TblEstGemsAux("TipoMovimentoPg"))) Then TxtTipoMovimentoPg = TblEstGemsAux("TipoMovimentoPg") Else TxtTipoMovimentoPg = ""
    If Not (IsNull(TblEstGemsAux("Cf"))) Then TxtCf = TblEstGemsAux("Cf") Else TxtCf = ""
    If Not (IsNull(TblEstGemsAux("Ipi"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("Ipi"): Mascara: TxtIpi = MascRet
    If Not (IsNull(TblEstGemsAux("Icms"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("Icms"): Mascara: TxtIcms = MascRet
    If Not (IsNull(TblEstGemsAux("IcmsDevido"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("IcmsDevido"): Mascara: TxtIcmsDevido = MascRet
    If Not (IsNull(TblEstGemsAux("IcmsSt"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("IcmsSt"): Mascara: TxtIcmsSt = MascRet
    TxtIcmsStProd = TxtIcmsSt
    If Not (IsNull(TblEstGemsAux("SegFrete"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("SegFrete"): Mascara: TxtSegFrete = MascRet
    If Not (IsNull(TblEstGemsAux("DespAces"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("DespAces"): Mascara: TxtDespAces = MascRet
    If Not (IsNull(TblEstGemsAux("Desconto"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("Desconto"): Mascara: TxtDesconto = MascRet
    If Not (IsNull(TblEstGemsAux("DescontoProduto"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("DescontoProduto"): Mascara: TxtDescontoProduto = MascRet
    If Not (IsNull(TblEstGemsAux("DespDiversas"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("DespDiversas"): Mascara: TxtDespDiversas = MascRet
    If Not (IsNull(TblEstGemsAux("DespDiversasTr"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("DespDiversasTr"): Mascara: TxtDespDiversasTr = MascRet
    If Not (IsNull(TblEstGemsAux("PautaFiscal"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("PautaFiscal"): Mascara: TxtPautaFiscal = MascRet
    If Not (IsNull(TblEstGemsAux("AReceber"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("AReceber"): Mascara: TxtAReceber = MascRet
    If Not (IsNull(TblEstGemsAux("BaseIpi"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("BaseIpi"): Mascara: TxtBaseIpi = MascRet
    If Not (IsNull(TblEstGemsAux("BaseIcms"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("BaseIcms"): Mascara: TxtBaseIcms = MascRet
    If Not (IsNull(TblEstGemsAux("ValorContabil"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("ValorContabil"): Mascara: TxtValorContabil = MascRet
    If Not (IsNull(TblEstGemsAux("ValorTotal"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("ValorTotal"): Mascara: TxtValorTotal = MascRet
    If Not (IsNull(TblEstGemsAux("Observacao"))) Then TxtObservacao = TblEstGemsAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblEstGemsAux("ContabilCalcular"))) Then TxtContabilCalcular = TblEstGemsAux("ContabilCalcular") Else TxtContabilCalcular = ""
    DescricaoDocumentoEspecie
    DescricaoDocumentoEmitente
    DescricaoTipoMovimento
    DescricaoTipoMovimentoPg
    DescricaoCF
    DescricaoCfop
    FornecedorAnterior = TxtDocumentoEmitente
    '****************************************************************************************************************************
    '********************************************* GAREGNRE  ********************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("GnreValor"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("GnreValor"): Mascara: TxtGnreValor = MascRet
    If Not (IsNull(TblEstGemsAux("GareValor"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("GareValor"): Mascara: TxtGareValor = MascRet
    If Not (IsNull(TblEstGemsAux("GareNaoCalc"))) Then ChkGareNaoCalc.Value = 1 Else ChkGareNaoCalc.Value = 0
    If Not (IsNull(TblEstGemsAux("GnreData"))) Then TxtGnreData = TblEstGemsAux("GnreData") Else TxtGnreData = ""
    If Not (IsNull(TblEstGemsAux("GarePagamento"))) Then TxtGarePagamento = TblEstGemsAux("GarePagamento") Else TxtGarePagamento = ""
    If Not (IsNull(TblEstGemsAux("GareDocumento"))) Then TxtGareDocumento = TblEstGemsAux("GareDocumento") Else TxtGareDocumento = ""
    If Not (IsNull(TblEstGemsAux("GareAutenticacao"))) Then TxtGareAutenticacao = TblEstGemsAux("GareAutenticacao") Else TxtGareAutenticacao = ""
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("IcmsBaseFonte"))) Then MascTip = "999999999999#,##": MascCpo = TblEstGemsAux("IcmsBaseFonte"): Mascara: TxtIcmsBaseFonte = MascRet
    If Not (IsNull(TblEstGemsAux("FreteItem"))) Then TxtFreteItem = TblEstGemsAux("FreteItem") Else TxtFreteItem = ""
    If Not (IsNull(TblEstGemsAux("FreteNota"))) Then TxtFreteNota = TblEstGemsAux("FreteNota") Else TxtFreteNota = ""
    If Not (IsNull(TblEstGemsAux("FreteAliquota"))) Then MascTip = "9#": MascCpo = TblEstGemsAux("FreteAliquota"): Mascara: TxtFreteAliquota = MascRet
    If Not (IsNull(TblEstGemsAux("DespAcesItem"))) Then TxtDespAcesItem = TblEstGemsAux("DespAcesItem") Else TxtDespAcesItem = ""
    If Not (IsNull(TblEstGemsAux("DespAcesAliquota"))) Then MascTip = "9#": MascCpo = TblEstGemsAux("DespAcesAliquota"): Mascara: TxtDespAcesAliquota = MascRet
    If Not (IsNull(TblEstGemsAux("DescontoItem"))) Then TxtDescontoItem = TblEstGemsAux("DescontoItem") Else TxtDescontoItem = ""
    '****************************************************************************************************************************
    If Fisco = True Then FraProdutoPrincipal.Enabled = True
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4 ******************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("Aplicacao"))) Then TxtAplicacao = TblEstGemsAux("Aplicacao") Else TxtAplicacao = ""
    If Not (IsNull(TblEstGemsAux("CCustoRat"))) Then TxtCCustoRat = TblEstGemsAux("CCustoRat") Else TxtCCustoRat = ""
    If Not (IsNull(TblEstGemsAux("RegContabil"))) Then LblRegContabil.Caption = TblEstGemsAux("RegContabil") Else LblRegContabil.Caption = ""
    '****************************************************************************************************************************
    '********************************************* PAGAR 5 **********************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("PagarCalcular"))) Then TxtPagarCalcular = TblEstGemsAux("PagarCalcular") Else TxtPagarCalcular = ""
    '****************************************************************************************************************************
    '********************************************* FISCAIS 6 ********************************************************************
    '****************************************************************************************************************************
    If Not (IsNull(TblEstGemsAux("FiscaisCalcular"))) Then TxtFiscaisCalcular = TblEstGemsAux("FiscaisCalcular") Else TxtFiscaisCalcular = ""
    If Not (IsNull(TblEstGemsAux("ObservacaoFiscal"))) Then TxtObservacaoFiscal = TblEstGemsAux("ObservacaoFiscal") Else TxtObservacaoFiscal = ""
    If Not (IsNull(TblEstGemsAux("RegFiscal"))) Then TxtRegFiscal = TblEstGemsAux("RegFiscal") Else TxtRegFiscal = ""
    '****************************************************************************************************************************
    Registro = TxtRegistro
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Okk = False
    If TxtUsuarioCadastro = "" Then Okk = True
    If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (TxtEmpresaEntrada = "48" Or TxtEmpresaSaida = "48") And EmpresaFixa = "00" Then Okk = False
    If Okk = True Then
        SQL = " UPDATE EstGems SET UsuarioCadastro = " + MSqlStr(UsuarioOracle) + " WHERE Registro = " + MSqlStr(TblEstGems("Registro"))
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    LblPrazObs.Visible = True
    LblNavegacaoDescricao
    AnalisaCampos
    '****************************************************************************************************************************
    CriarTabelaTmp
    '****************************************************************************************************************************
1000
    CarregaListaDesconto
    If (TxtTipoGems = "4" Or TxtTipoGems = "7" Or TxtTipoGems = "8") And MVal(TxtValorTotal) = 0 Then
        If MVal(EmpresaFixa) = 0 Then Calcular
    End If
    '****************************************************************************************************************************
    If TxtConferidoOk = "X" Then
        CmdConferido.Picture = ConferidoImgSim
        CmdConferido.Enabled = False
    Else
        CmdConferido.Picture = ConferidoImgNao
        CmdConferido.Enabled = True
    End If
    '****************************************************************************************************************************
    CalculoTotal = False
    '****************************************************************************************************************************
    TxtDocumento.ToolTipText = ""
    If TxtDocumento = Right(TxtRegistro, 6) And TxtTipoGems = "2" Then
       TxtDocumento.ToolTipText = "Documento Gravado Internamente com o Número : " + TxtDocumento
       TxtDocumento = "000000"
    End If
    TestaGnreOk = Timer - 10
    TestaGnre
    Screen.MousePointer = 0
End Sub
Private Sub CriarTabelaTmp()
    DoEvents
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  EstGemsItemTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItem " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4 ******************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE  EstGemsAplicacaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  EstGemsAplicacaoTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsAplicacao " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If TxtTipoMovimento <> "" Then
        SQL = " UPDATE EstGemsAplicacaoTmp SET  " + Chr(13)
        SQL = SQL + " TipoMovimento = " + MSqlStr(TxtTipoMovimento)
        SQL = SQL + " WHERE  TipoMovimento IS NULL"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '********************************************* PAGAR 5 **********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsPagarTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  EstGemsPagarTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsPagar " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '********************************************* FISCAIS 6 ********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsFiscaisTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO  EstGemsFiscaisTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsFiscais " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    DisplayProduto
    DisplayAplicacao
    DisplayPagar
    DisplayFiscais
    '****************************************************************************************************************************
    TestaGnre
End Sub
Private Sub CmdOkEfetivar_GotFocus()
    On Error Resume Next
    CmdOkEfetivar.SetFocus
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    If Opcao <> "M" Then
        CalcularDesconto
    End If
    FraDesconto.Visible = False
    If TxtGridProduto(0) <> "" Then
        MsgBox UCase("Passe a alteração nos produtos ..."), , UCase("Atenção !!!")
        TabNavegacao.Tab = 2
        TxtGridProduto(0).SetFocus
        Exit Sub
    End If
    If TxtGridPagar(0) <> "" Then
        MsgBox UCase("Passe a alteração nos pagar ..."), , UCase("Atenção !!!")
        TabNavegacao.Tab = 4
        TxtGridProduto(0).SetFocus
        Exit Sub
    End If
    Botao_Gravar
End Sub
Private Sub CmdOkEfetivar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub CmdAjusteReg_Click()
    Dim EmpIn As String
    '****************************************************************************************************************************
    EmpIn = "(" + MSqlStr(EmpresaBasica) + ")"
    '****************************************************************************************************************************
    SQL = "SELECT Max(Data) FROM EstGems" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " RegFiscal IS NOT  NULL " + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " EmpresaEntrada IN " + EmpIn + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Empresa IN " + EmpIn + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    UltimaData = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Msg = MsgBox("Ultima data efetivada : " + CStr(Format(UltimaData, "DD/MM/YYYY")) + Chr(13) + Chr(13) + "Deseja Ajustar a Numeração de Registros Fiscais ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    '****************************************************************************************************************************
    EmpIn = "(" + MSqlStr(EmpresaBasica) + ")"
    '****************************************************************************************************************************
    If Msg = vbYes Then
        SQL = "SELECT UsuarioCadastro , Count(*) AS Qtd FROM EstGems" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " TipoGems IN (" + MSqlStr("1") + "," + MSqlStr("2") + ")" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " (RegFiscal IS NULL " + Chr(13)
        SQL = SQL + " OR" + Chr(13)
        SQL = SQL + " RegFiscal = 0)" + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " EmpresaEntrada IN " + EmpIn + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " Empresa IN " + EmpIn + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
        SQL = SQL + " Data = " + MascRetSql
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Registro IN (SELECT Registro FROM EstGemsFiscais)"
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Registro NOT IN (SELECT Registro FROM EstGemsPagar WHERE Empresa >" + AspTip + "50" + AspTip + " GROUP BY Registro )"
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE Fiscal =" + MSqlStr("X") + " )"
        SQL = SQL + " AND Cfop <> " + MSqlStr("9999") + Chr(13)
        SQL = SQL + " AND" + Chr(13)
        SQL = SQL + " Cfop < " + AspTip + "5000" + AspTip
        SQL = SQL + " GROUP BY UsuarioCadastro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Msg = MsgBox(UCase("Todos os Registro Já Ajustado") + Chr(13) + Chr(13) + "AJUSTAR NOVAMENTE AGORA ???", vbExclamation + vbYesNo + vbDefaultButton1, "Registros por Usuário !!!")
            If Msg = vbNo Then Exit Sub
        Else
            If MVal(TblCons("Qtd")) = 0 Then
                Msg = MsgBox(UCase("Todos os Registro Já Ajustado") + Chr(13) + Chr(13) + "AJUSTAR NOVAMENTE AGORA ???", vbExclamation + vbYesNo + vbDefaultButton1, "Registros por Usuário !!!")
                If Msg = vbNo Then Exit Sub
            End If
        End If
        Ms = ""
        While Not (TblCons.EOF)
            Ms = Ms + MNull(TblCons("UsuarioCadastro")) + "  " + CStr(TblCons("Qtd")) + "  Lançamentos " + vbCrLf
            TblCons.MoveNext
        Wend
        Msg = MsgBox(Ms + Chr(13) + Chr(13) + "         AJUSTAR AGORA ???", vbExclamation + vbYesNo + vbDefaultButton1, "Registros por Usuário !!!")
        If Msg = vbYes Then
            '********************************************************************************************************************
            DtIni = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
            MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
            MaxData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
            For A = 1 To 31
                If Format((CDate(TblWorkEmp("Data")) + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
                MaxData = Format((CDate(TblWorkEmp("Data")) + A), "DD/MM/YYYY")
            Next A
            MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
            '********************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '********************************************************************************************************************
            SQL = " UPDATE EstGems SET RegFiscal = NULL " + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " Empresa IN " + EmpIn + Chr(13)
            MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Data >= " + MascRetSql
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "SELECT Max(SUBSTR(RegFiscal,7,4)) FROM EstGems"
            SQL = SQL + " WHERE"
            SQL = SQL + " TipoGems IN (" + MSqlStr("1") + "," + MSqlStr("2") + ")" + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " EmpresaEntrada IN " + EmpIn + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Empresa IN " + EmpIn + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + " Data BETWEEN " + DtIni + " AND " + DtFin
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons(0)) Then
                RegFiscal = EmpresaBasica + Format(TblWorkEmp("Data"), "MMYY") + "0000"
            Else
                RegFiscal = TblCons(0)
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "SELECT Registro FROM EstGems" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " TipoGems IN (" + MSqlStr("1") + "," + MSqlStr("2") + ")" + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " (RegFiscal IS NULL " + Chr(13)
            SQL = SQL + " OR" + Chr(13)
            SQL = SQL + " RegFiscal = 0)" + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " EmpresaEntrada IN " + EmpIn + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Empresa IN " + EmpIn + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + " Data = " + MascRetSql
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Registro IN (SELECT Registro FROM EstGemsFiscais)"
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Registro NOT IN (SELECT Registro FROM EstGemsPagar WHERE Empresa >" + AspTip + "50" + AspTip + " GROUP BY Registro )"
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " DocumentoEspecie IN (SELECT Codigo FROM CobDocTipo WHERE Fiscal =" + MSqlStr("X") + " )"
            SQL = SQL + " AND Cfop <> " + MSqlStr("9999") + Chr(13)
            SQL = SQL + " AND" + Chr(13)
            SQL = SQL + " Cfop < " + AspTip + "5000" + AspTip
            SQL = SQL + " ORDER BY UsuarioCadastro, Registro"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
            TblCons.MoveFirst
                While Not (TblCons.EOF)
                    RegFiscal = RegFiscal + 1
                    MascTip = "##########": MascCpo = RegFiscal: Mascara
                    RegFiscal = EmpresaBasica + Format(TblWorkEmp("Data"), "MMYY") + Right(MascRet, 4)
                    SQL = "UPDATE EstGems SET RegFiscal = " + AspTip + RegFiscal + AspTip
                    SQL = SQL + " WHERE"
                    SQL = SQL + " Registro = " + AspTip + TblCons("Registro") + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
        End If
    End If
End Sub

Private Sub CmdCalcularPagar_Click()
    CalculoTotal = True
    CalcularTotal
    CalcularPagar
End Sub
Private Sub CmdCalcular_Click()
    If TxtDocumentoEspecie = "CT" And MVal(TxtSegFrete) = 0 Then TabNavegacao.Tab = 1: TxtSegFrete.SetFocus: Exit Sub
    CalculoAutomatico = False
    Calcular
    DisplayProduto
    CalcularPagar
    AplicacaoOk = False
    CalcularAplicacao
    CmdOkEfetivar.SetFocus
    Screen.MousePointer = 0
End Sub
Private Sub CmdCalcular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    If LblBloqueio.Visible = True And Dba = False Then
        MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO COM BLOQUEIO FINAL"
        GoTo ExitSub
    End If
    '****************************************************************************************************************************
    If Opcao = "A" And TxtConferidoOk = "X" And TxtEmpresa = "46" Then
        If TabelaExiste("CompraAlmox") = True Then
            SQL = "SELECT DistribuidoOk FROM CompraAlmox WHERE GemsSai = " + MSqlStr(TxtRegistro)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons("DistribuidoOk")) Then
               MsgBox "NÃO MARCADO COMO CONFERIDO POIS NÃO HOUVE DISTRIBUIÇÃO DO MATERIAL !!!", vbExclamation, "Atenção ! ! !"
               TxtConferidoOk = ""
            End If
        End If
    End If
    If CalculoAutomatico = False Then
        If TxtEstoqueOk = "X" Then
            If Fisco = False Then
                MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO EFETIVADO NO ESTOQUE"
                GoTo ExitSub
            Else
                MsgBox "REGISTRO JÁ ESTAVA EFETIVADO NO ESTOQUE !!!", vbExclamation, "Atenção ! ! !"
            End If
        End If
        If TxtEstoqueFiscalOk = "X" Then
            If Fisco = False Then
                MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO EFETIVADO NO ESTOQUE FISCAL"
                GoTo ExitSub
            Else
                MsgBox "REGISTRO JÁ ESTAVA EFETIVADO NO ESTOQUE FISCAL!!!", vbExclamation, "Atenção ! ! !"
            End If
        End If
        If TxtPagarOk = "X" Then
            If Fisco = False Then
                MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO EFETIVADO NO PAGAR"
                GoTo ExitSub
            Else
                MsgBox "REGISTRO JÁ ESTAVA  EFETIVADO NO PAGAR !!!", vbExclamation, "Atenção ! ! !"
            End If
        End If
        If TxtReceberOk = "X" Then
            If Fisco = False Then
                MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO EFETIVADO NO RECEBER"
                GoTo ExitSub
            Else
                MsgBox "REGISTRO JÁ ESTAVA  EFETIVADO NO RECEBER !!!", vbExclamation, "Atenção ! ! !"
            End If
        End If
    End If
    If SalvarArquivo = False Then
        If IsNull(TxtDocumentoEmitente) Then
            SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaBasica)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CnpjEmp = TblCons("Cnpj")
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + MSqlStr(CnpjEmp) + " ORDER BY Tipo,Codigo"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtDocumentoEmitente = TblCons("Codigo")
            TxtDocumentoCnpjCpf = CnpjEmp
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        If Opcao <> "E" Then
            If MVal(EmpresaFixa) = 0 Then Calcular
        End If
    End If
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    If TxtDocumento = "000000" Then
      TxtDocumento = Right(TxtRegistro, 6)
    End If
    '****************************************************************************************************************************
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "################"
    '****************************************************************************************************************************
    '********************************************* SPED *************************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Importacao": CpoTxt(NCpo) = TxtImportacao: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ImportacaoNumero": CpoTxt(NCpo) = TxtImportacaoNumero: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNfe": CpoTxt(NCpo) = TxtChaveNfe: CpoMas(NCpo) = "A44"
    NCpo = NCpo + 1: Cpo(NCpo) = "ChaveCte": CpoTxt(NCpo) = TxtChaveCte: CpoMas(NCpo) = "A44"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndPgto": CpoTxt(NCpo) = TxtIndPgto: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = TxtPrazo: CpoMas(NCpo) = "A1024"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TxtTipoGems: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = TxtEmpresaEntrada: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = TxtEmpresaSaida: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = TxtLocal: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = TxtPedido: CpoMas(NCpo) = "A329"
    '****************************************************************************************************************************
    If Not (Opcao = "A" And EmpresaFixa = "00" And Empresa = "48") Then
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = TxtConferidoOk: CpoMas(NCpo) = "A1"
    End If
    '****************************************************************************************************************************
    If TxtConferidoOk = "X" And TxtUsuarioCadastro = "" Then
        TxtUsuarioCadastro = UsuarioOracle
    End If
    '****************************************************************************************************************************
    If MVal(TxtDocumento) = 0 And (TxtEmpresaSaida = "48" Or TxtEmpresaEntrada = "48") Then
        TxtUsuarioCadastro = ""
    End If
    '****************************************************************************************************************************
    If MVal(TxtDocumento) <> 0 And TxtUsuarioCadastro = "" Then
        TxtUsuarioCadastro = UsuarioOracle
    End If
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = TxtUsuarioCadastro: CpoMas(NCpo) = "A30"
    '****************************************************************************************************************************
    If Opcao = "D" Then
        TxtEtiquetaOk = ""
        TxtEstoqueOk = ""
        TxtEstoqueFiscalOk = ""
        TxtPagarOk = ""
        TxtReceberOk = ""
        TxtConferidoOk = ""
        TxtDocumento = Right(TxtRegistro, 6)
    End If
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "EtiquetaOk": CpoTxt(NCpo) = TxtEtiquetaOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = TxtEstoqueOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueFiscalOk": CpoTxt(NCpo) = TxtEstoqueFiscalOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = TxtPagarOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = TxtReceberOk: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* CONTABIL 2 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = TxtDocumento: CpoMas(NCpo) = "999######": DocPos = NCpo
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = TxtDocumentoSerie: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = TxtDocumentoEspecie: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = TxtDocumentoData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = TxtDocumentoEmitente: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = TxtDocumentoCnpjCpf: CpoMas(NCpo) = "A18"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoPg": CpoTxt(NCpo) = TxtTipoMovimentoPg: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = TxtCf: CpoMas(NCpo) = "#######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfop: CpoMas(NCpo) = "A4"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = TxtIpi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = TxtIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevido": CpoTxt(NCpo) = TxtIcmsDevido: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = TxtIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = TxtSegFrete: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = TxtDespAces: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = TxtDesconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoProduto": CpoTxt(NCpo) = TxtDescontoProduto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversas": CpoTxt(NCpo) = TxtDespDiversas: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversasTr": CpoTxt(NCpo) = TxtDespDiversasTr: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "PautaFiscal": CpoTxt(NCpo) = TxtPautaFiscal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AReceber": CpoTxt(NCpo) = TxtAReceber: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = TxtBaseIpi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = TxtBaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = TxtValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = TxtValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = TxtContabilCalcular: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* PRODUTO **********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsBaseFonte": CpoTxt(NCpo) = TxtIcmsBaseFonte: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = TxtFreteItem: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteNota": CpoTxt(NCpo) = TxtFreteNota: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = TxtFreteAliquota: CpoMas(NCpo) = "9#"
    NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesItem": CpoTxt(NCpo) = TxtDespAcesItem: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesAliquota": CpoTxt(NCpo) = TxtDespAcesAliquota: CpoMas(NCpo) = "9#"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = TxtDescontoItem: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* GAREGNRE  ********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = TxtGnreValor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "GareValor": CpoTxt(NCpo) = TxtGareValor: CpoMas(NCpo) = "999999999999#.##"
    If ChkGareNaoCalc.Value = 1 Then
       NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    Else
       NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = "": CpoMas(NCpo) = "A1"
    End If
    NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = TxtGnreData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "GarePagamento": CpoTxt(NCpo) = TxtGarePagamento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "GareDocumento": CpoTxt(NCpo) = TxtGareDocumento: CpoMas(NCpo) = "A14"
    NCpo = NCpo + 1: Cpo(NCpo) = "GareAutenticacao": CpoTxt(NCpo) = TxtGareAutenticacao: CpoMas(NCpo) = "A25"
    '****************************************************************************************************************************
    '********************************************* APLICACAO ********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = TxtAplicacao: CpoMas(NCpo) = "A100"
    NCpo = NCpo + 1: Cpo(NCpo) = "CCustoRat": CpoTxt(NCpo) = TxtCCustoRat: CpoMas(NCpo) = "#####"
    '****************************************************************************************************************************
    '********************************************* PAGAR ************************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "PagarCalcular": CpoTxt(NCpo) = TxtPagarCalcular: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* FISCAIS **********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = TxtFiscaisCalcular: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = TxtObservacaoFiscal: CpoMas(NCpo) = "A100"
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = TxtRegFiscal: CpoMas(NCpo) = "A10"
    If SalvarArquivo = False Then
        '************************************************************************************************************************
        '***************************************** AJUSTANDO ImpostoS ***********************************************************
        '************************************************************************************************************************
        SQL = "UPDATE EstGemsFiscaisTmp SET "
        SQL = SQL + " IcmsImposto = TRUNC(IcmsBase * Aliquota + .5)/100 ,"
        SQL = SQL + " IpiImposto = TRUNC(IpiCredito * 100 + .5)/100"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** ESTGEMSDESCONTO **************************************************************
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** ESTMOVIMENTO *****************************************************************
        '************************************************************************************************************************
        SQL = " DELETE EstMovimento " + Chr(13)
        SQL = SQL + " WHERE Gems = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** CAPPROCESSO ******************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Processo FROM CapProcesso"
        SQL = SQL + " WHERE GemRegistro = " + MSqlStr(Registro) + Chr(13)
        SQL = SQL + " AND   PagamentoData IS NULL " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Processo = TblCons("Processo")
            SQL = " DELETE CapProcessoDescTipo " + Chr(13)
            SQL = SQL + " WHERE Processo = " + MSqlStr(Processo)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = " DELETE CapProcesso " + Chr(13)
            SQL = SQL + " WHERE Processo = " + MSqlStr(Processo)
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGemsItem WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGemsAplicacao WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGemsPagar WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGemsFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** HEARD ************************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGems WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Or Opcao = "D" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        Mult = False: DocOk = False
        If Right(TxtRegistro, 6) = TxtDocumento Or Opcao = "D" Then
           DocOk = True
        End If
10
        SQL = "SELECT Registro FROM EstGems WHERE Registro = " + MSqlStr(TxtRegistro) + " FOR UPDATE"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            TxtRegistro = PFormat(TxtRegistro, "################")
            CpoTxt(1) = TxtRegistro
            If DocOk = True Then
               CpoTxt(1) = TxtRegistro
               CpoTxt(DocPos) = Right(TxtRegistro, 6)
            End If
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
                    CpoDad = MSqlStr(Trim(MascRet))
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
        '********************************************************************************************************************
        '************************************* PRODUTO **********************************************************************
        '********************************************************************************************************************
        SQL = "UPDATE EstGemsItemTmp SET Unitario = Total / Quantidade WHERE Quantidade <> 0"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If Mult = True Then
            SQL = "UPDATE EstGemsItemTmp SET Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
        End If
        SQL = "INSERT INTO EstGemsItem "
        SQL = SQL + " SELECT * FROM EstGemsItemTmp"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        If TxtTipoGems = "1" Or TxtTipoGems = "4" Or TxtTipoGems = "6" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
            If Mult = True Then
                SQL = "UPDATE EstGemsAplicacaoTmp SET Registro = " + MSqlStr(TxtRegistro)
                AbreTabela.SqlSELECT (SQL)
            End If
            SQL = "INSERT INTO EstGemsAplicacao "
            SQL = SQL + " SELECT * FROM EstGemsAplicacaoTmp"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
            If Mult = True Then
                SQL = "UPDATE EstGemsPagarTmp SET Registro = " + MSqlStr(TxtRegistro)
                AbreTabela.SqlSELECT (SQL)
            End If
            SQL = "INSERT INTO EstGemsPagar "
            SQL = SQL + " SELECT * FROM EstGemsPagarTmp"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        If TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6" Then
            If Mult = True Then
                SQL = "UPDATE EstGemsFiscaisTmp SET Registro = " + MSqlStr(TxtRegistro)
                AbreTabela.SqlSELECT (SQL)
            End If
            SQL = "INSERT INTO EstGemsFiscais "
            SQL = SQL + " SELECT * FROM EstGemsFiscaisTmp"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** ESTGEMSDESCONTO **************************************************************
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        For A = 0 To ListaDesconto.ListCount - 1
            SQL = "INSERT INTO EstGemsDesc (Registro, TipoMovimento, Valor) VALUES("
            SQL = SQL + MSqlStr(TxtRegistro) + ", "
            SQL = SQL + AspTip + Left(ListaDesconto.List(A), 3) + AspTip + ", "
            MascTip = "999999#.##": MascCpo = Mid(ListaDesconto.List(A), 35): Mascara
            SQL = SQL + MSqlStr(MascRet) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Registro Alterado ...", vbExclamation, "Atenção  ! ! !"
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE EstGems SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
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
        '***************************************** ESTGEMSDESCONTO **************************************************************
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        For A = 0 To ListaDesconto.ListCount - 1
            SQL = "INSERT INTO EstGemsDesc (Registro, TipoMovimento, Valor) VALUES("
            SQL = SQL + MSqlStr(TxtRegistro) + ", "
            SQL = SQL + AspTip + Left(ListaDesconto.List(A), 3) + AspTip + ", "
            MascTip = "999999#.##": MascCpo = Mid(ListaDesconto.List(A), 35): Mascara
            SQL = SQL + MSqlStr(MascRet) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        '************************************************************************************************************************
        '***************************************** PRODUTO **********************************************************************
        '************************************************************************************************************************
        'EXCLUINDO AS DIFERENTES
        '************************************************************************************************************************
        SQL = "DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Registro = " + MSqlStr(TxtRegistro) + Chr(13)
        'SQL = SQL + " AND " + Chr(13)
        'SQL = SQL + " Produto NOT IN (SELECT Produto FROM " + Chr(13)
        'SQL = SQL + "                                   (SELECT * FROM EstGemsItem " + Chr(13)
        'SQL = SQL + "                                    WHERE " + Chr(13)
        'SQL = SQL + "                                    Registro = " +msqlstr(TxtRegistro) + Chr(13)
        'SQL = SQL + "                                    MINUS " + Chr(13)
        'SQL = SQL + "                                    SELECT *  FROM EstGemsItemTmp) " + Chr(13)
        'SQL = SQL + "                )"
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        '************************************* PRODUTO **********************************************************************
        '********************************************************************************************************************
        SQL = "UPDATE EstGemsItemTmp SET Unitario = Total / Quantidade WHERE Quantidade <> 0 "
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO EstGemsItem "
        SQL = SQL + " SELECT * FROM EstGemsItemTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        'SQL = SQL + " AND " + Chr(13)
        'SQL = SQL + " Produto NOT IN (SELECT Produto FROM " + Chr(13)
        'SQL = SQL + "                                   (SELECT * FROM EstGemsItem " + Chr(13)
        'SQL = SQL + "                                    WHERE " + Chr(13)
        'SQL = SQL + "                                    Registro = " +msqlstr(TxtRegistro) + Chr(13)
        'SQL = SQL + "                                    MINUS " + Chr(13)
        'SQL = SQL + "                                    SELECT *  FROM EstGemsItemTmp) " + Chr(13)
        'SQL = SQL + "                )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '***************************************** APLICACAO ********************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGemsAplicacao WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If TxtTipoGems = "1" Or TxtTipoGems = "4" Or TxtTipoGems = "6" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
            SQL = "INSERT INTO EstGemsAplicacao "
            SQL = SQL + " SELECT * FROM EstGemsAplicacaoTmp  WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGemsPagar WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
            SQL = "INSERT INTO EstGemsPagar "
            SQL = SQL + " SELECT * FROM EstGemsPagarTmp WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        '***************************************** FISCAIS **********************************************************************
        '************************************************************************************************************************
        SQL = "DELETE EstGemsFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6" Then
            SQL = "INSERT INTO EstGemsFiscais "
            SQL = SQL + " SELECT * FROM EstGemsFiscaisTmp WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If SalvarArquivo = False Then
        SQL = " UPDATE EstGemsItem SET " + Chr(13)
        If TxtEtiquetaOk <> "" Then
            SQL = SQL + " Etiqueta = " + MSqlStr("X") + ", "
        Else
            SQL = SQL + " Etiqueta = Null, "
        End If
        If TxtEstoqueOk <> "" Then
            SQL = SQL + " Estoque = " + MSqlStr("X") + " "
        Else
            SQL = SQL + " Estoque = Null "
        End If
        SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If TxtEstoqueOk = "" Then
            SQL = " DELETE EstMovimento " + Chr(13)
            SQL = SQL + " WHERE Gems = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
        End If
        If TxtEstoqueFiscalOk = "" Then
            SQL = " DELETE LivEstMovimento " + Chr(13)
            SQL = SQL + " WHERE Gems = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
        End If
        If TxtPagarOk = "" Then
            '************************************************************************************************************************
            '***************************************** CAPPROCESSO ******************************************************************
            '************************************************************************************************************************
            SQL = "SELECT Processo FROM CapProcesso"
            SQL = SQL + " WHERE GemRegistro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + " AND   PagamentoData IS NULL " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Processo = TblCons("Processo")
                SQL = " DELETE CapProcessoDescTipo " + Chr(13)
                SQL = SQL + " WHERE Processo = " + MSqlStr(Processo)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " DELETE CapProcesso " + Chr(13)
                SQL = SQL + " WHERE Processo = " + MSqlStr(Processo)
                AbreTabela.SqlSELECT (SQL)
            End If
            Set TblCons = Nothing
        End If
    End If
ExitSub:
    If CalcularConferir = True Then
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        '****************************************************************************************************************************
        Arquivo.CommitTrans
        '****************************************************************************************************************************
        Exit Sub
    End If
    If CalculoAutomatico = False Then
        If Opcao = "I" Or Opcao = "A" Then
            If TxtTipoGems = "1" Then
               If CDate(TxtData) >= CDate(Date - 1) Then
                    Transfer = "GEMS:" + TxtRegistro
                    On Error Resume Next
                    FrmSimilar.Show
                End If
            End If
        End If
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    '****************************************************************************************************************************
    CmdGareGnre.Visible = False
    If VerificacaoContabil = True Then Exit Sub
    MensStatusBar ""
    LblBloqueio.Visible = False
    '****************************************************************************************************************************
    TestaGnreOk = 0
    '****************************************************************************************************************************
    If EmpresaBasica <= "50" Then
        LblValorContabil = "&Vr.Tot.Contábil:"
    Else
        LblValorContabil = "&Vr.Total:"
    End If
    '****************************************************************************************************************************
    ObsFiscal(0) = ""
    ObsFiscal(1) = ""
    ObsFiscal(2) = ""
    ObsFiscal(3) = ""
    ObsFiscal(4) = ""
    LblNavegacao(0) = ""
    LblNavegacao(1) = ""
    LblObsFiscal.Visible = False
    On Error Resume Next
    '****************************************************************************************************************************
    Salvar = False
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsItemTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsAplicacaoTmp"
    AbreTabela.SqlSELECT (SQL)
    AplicacaoOk = False
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsPagarTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsFiscaisTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    TxtRegFiscal.ToolTipText = ""
    If OptNaoConferido.Value = False Then
        TabNavegacao.Tab = 0
    End If
    BotaoGravarOk = False
    FraDesconto.Visible = False
    ListaDesconto.Clear
    TxtDescTipo = ""
    LblDescTipoDescricao = ""
    '****************************************************************************************************************************
    TxtRegistro = ""
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    FraCadastroPrincipal.Enabled = True
    '****************************************************************************************************************************
    TxtData = ""
    TxtPrazo = ""
    LblPrazObs.Visible = False
    TxtNovaEmpresa = ""
    TxtEmpresa = ""
    LblEmpresaDescricao.Caption = ""
    TxtTipoGems = ""
    TxtEmpresaEntrada = ""
    LblEmpresaEntradaDescricao.Caption = ""
    TxtEmpresaSaida = ""
    LblEmpresaSaidaDescricao.Caption = ""
    TxtLocal = ""
    LblLocalDescricao.Caption = ""
    TxtPedido = ""
    TxtUsuarioCadastro = ""
    TxtConferidoOk = ""
    TxtEtiquetaOk = ""
    TxtEstoqueOk = ""
    TxtEstoqueFiscalOk = ""
    TxtPagarOk = ""
    TxtReceberOk = ""
    '****************************************************************************************************************************
    '********************************************* CONTABIL 2 *******************************************************************
    '****************************************************************************************************************************
    If TipoEmpresa = "M" Then
       LblIcmsDevido.Visible = True
       TxtIcmsDevido.Visible = True
    Else
       LblIcmsDevido.Visible = False
       TxtIcmsDevido.Visible = False
    End If
    '****************************************************************************************************************************
    FornecedorAnterior = ""
    TxtDocumento = ""
    TxtDocumentoSerie = ""
    TxtDocumentoEspecie = ""
    TxtDocumentoData = ""
    TxtCfop = ""
    LblCfopDescricao.Caption = ""
    TxtDocumentoEmitente = ""
    TxtDocumentoCnpjCpf = ""
    LblDocumentoEmitenteDescricao.Caption = ""
    TxtTipoMovimento = ""
    BloqCompra = False
    LblTipoMovimentoDescricao.Caption = ""
    TxtTipoMovimentoPg = ""
    LblTipoMovimentoPgDescricao.Caption = ""
    TxtCf = ""
    If ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO")) Then
        TxtTipoMovimentoPg.Locked = True
        TxtCf.Locked = True
    End If
    LblCFDescricao.Caption = ""
    TxtIpi = "0,00"
    TxtIcms = "0,00"
    TxtIcmsDevido = "0,00"
    TxtIcmsSt = "0,00"
    TxtIcmsStProd = "0,00"
    TxtSegFrete = "0,00"
    TxtDespAces = "0,00"
    TxtDesconto = "0,00"
    TxtDescontoProduto = "0,00"
    TxtDespDiversas = "0,00"
    TxtDespDiversasTr = "0,00"
    TxtPautaFiscal = "0,00"
    TxtAReceber = "0,00"
    TxtBaseIpi = "0,00"
    TxtBaseIcms = "0,00"
    TxtValorContabil = "0,00"
    TxtValorTotal = "0,00"
    TxtObservacao = ""
    TxtContabilCalcular = ""
    '****************************************************************************************************************************
    '********************************************* GAREGNRE  ********************************************************************
    '****************************************************************************************************************************
    FraGare.Visible = False
    TxtGnreValor.ToolTipText = "A Pagar pelo Fornecedor"
    TxtGareValor.ToolTipText = "A Pagar na Data da Entrada da Nota Fiscal no Estado"
    TxtGnreValor = ""
    TxtGareValor = ""
    ChkGareNaoCalc.Value = 0
    TxtGnreData = ""
    TxtGarePagamento = ""
    TxtGareDocumento = ""
    TxtGareAutenticacao = ""
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    TxtIcmsBaseFonte = "0,00"
    LblProdutoInv.Visible = False
    TxtFreteItem = ""
    TxtFreteNota = ""
    TxtFreteAliquota = ""
    TxtDespAcesItem = ""
    TxtDespAcesAliquota = ""
    TxtDescontoItem = ""
    ChkVinculo.Value = 0
    '****************************************************************************************************************************
    For A = 0 To 22
        TxtGridProduto(A) = ""
    Next A
    TxtGridProduto(12).ToolTipText = ""
    ScrollProduto.Value = ScrollProduto.Min
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    On Error Resume Next
    TblGridEstGemsItem.Close
    On Error GoTo 0
    TblGridEstGemsItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProduto.DataSource = TblGridEstGemsItem
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4 ******************************************************************
    '****************************************************************************************************************************
    DBGridAplicacao.Columns(4).Caption = "Fator"
    DBGridAplicacao.Columns(5).Caption = "(%)"
    DBGridAplicacao.Columns(6).Caption = "Valor"
    '****************************************************************************************************************************
    TxtAplicacao = ""
    TxtCCustoRat = ""
    LblCCustoRatDescricao.Caption = ""
    LblRegContabil.Caption = ""
    '****************************************************************************************************************************
    For A = 0 To 6
        TxtGridAplicacao(A) = ""
    Next A
    ScrollAplicacao.Value = ScrollAplicacao.Min
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    On Error Resume Next
    TblGridEstGemsAplicacao.Close
    On Error GoTo 0
    TblGridEstGemsAplicacao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridAplicacao.DataSource = TblGridEstGemsAplicacao
    '****************************************************************************************************************************
    '********************************************* PAGAR 5 **********************************************************************
    '****************************************************************************************************************************
    TxtPagarCalcular = ""
    Pagar = False
    '****************************************************************************************************************************
    For A = 0 To 6
        TxtGridPagar(A) = ""
    Next A
    ScrollPagar.Value = ScrollPagar.Min
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridEstGemsPagar.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridEstGemsPagar.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPagar.DataSource = TblGridEstGemsPagar
    '****************************************************************************************************************************
    '********************************************* FISCAIS 6 ********************************************************************
    '****************************************************************************************************************************
    TxtFiscaisCalcular = ""
    TxtObservacaoFiscal = ""
    TxtRegFiscal = ""
    '****************************************************************************************************************************
    If EmpresaBasica > "50" Then
        FraFiscaisPrincipal.Visible = False
    End If
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    On Error Resume Next
    TblGridEstGemsFiscais.Close
    On Error GoTo 0
    TblGridEstGemsFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFiscais.DataSource = TblGridEstGemsFiscais
    '****************************************************************************************************************************
    For A = 0 To 11
        TxtGridFiscais(A) = ""
    Next A
    ScrollFiscais.Value = ScrollFiscais.Min
    '****************************************************************************************************************************
    ListaDesconto.Clear
    TxtDescTipo = ""
    LblDescTipoDescricao = ""
    TxtDescTipoValor = ""
    '****************************************************************************************************************************
    FocoPoint = False
    CalculoTotal = False
    '****************************************************************************************************************************
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: TxtEmpresa.SetFocus: Exit Sub
    If TxtTipoGems = "" Then TabNavegacao.Tab = 0: TxtTipoGems.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 1: TxtTipoMovimento.SetFocus: Exit Sub
    If TxtDocumento = "" Then TabNavegacao.Tab = 1: TxtDocumento.SetFocus: Exit Sub
    If TxtDocumentoEspecie = "" Then TabNavegacao.Tab = 1: TxtDocumentoEspecie.SetFocus: Exit Sub
    If TxtDocumentoData = "" Then TabNavegacao.Tab = 1: TxtDocumentoData.SetFocus: Exit Sub
    If TxtDocumento = "000000" Then
      TxtDocumento = Right(TxtRegistro, 6)
    End If
    '************************************************************************************************************************
    TestaGnre
    If CmdGareGnre.Visible = True And (Opcao = "I" Or Opcao = "A") Then
       If MVal(TxtGnreValor) = 0 And MVal(TxtGareValor) = 0 Then
           TabNavegacao.Tab = 1
           Ms = Ms + "Favor Informar Valores de GNRE ou GARE ..."
           MsgBox Ms, vbExclamation, "Atenção  ! ! !"
          Exit Sub
       End If
       If MVal(TxtGareValor) < 0 Then
           TabNavegacao.Tab = 1
           Ms = Ms + "Favor Verificar os Valores de GNRE ou GARE ..."
           MsgBox Ms, vbExclamation, "Atenção  ! ! !"
          Exit Sub
       End If
    End If
    '************************************************************************************************************************
    If TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
       If TxtDocumentoEmitente = "" Then TxtDocumentoEmitente = "00000-0"
    End If
    If TxtDocumentoEmitente = "" Then TabNavegacao.Tab = 1: TxtDocumentoEmitente.SetFocus: Exit Sub
    '************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Registro <> " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
    SQL = SQL + " AND   TipoGems = " + MSqlStr(TxtTipoGems) + Chr(13)
    SQL = SQL + " AND   TipoMovimento = " + MSqlStr(TxtTipoMovimento) + Chr(13)
    SQL = SQL + " AND   Documento = " + MSqlStr(TxtDocumento) + Chr(13)
    SQL = SQL + " AND   DocumentoEspecie = " + MSqlStr(TxtDocumentoEspecie) + Chr(13)
    SQL = SQL + " AND   DocumentoData = " + MSqlDat(TxtDocumentoData) + Chr(13)
    SQL = SQL + " AND   DocumentoEmitente = " + MSqlStr(TxtDocumentoEmitente)
    Set TblConsExist = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsExist.EOF) Then
        '************************************************************************************************************************
        Me.Hide
        '************************************************************************************************************************
        Ms = "VERIFIQUE QUE AS GEMS [" + TxtRegistro + " E " + TblConsExist("Registro") + " ]  ESTÃO COM OS DADOS REPETIDOS" + Chr(13) + Chr(13)
        Ms = Ms + "Empresa,TipoGems,Tipo de Movimento,Documento,Data do Documento,Especie e Emitente"
        MsgBox Ms, vbExclamation, "Atenção  ! ! !"
        '************************************************************************************************************************
        Me.Show
        '************************************************************************************************************************
        Set TblConsExist = Nothing
        TabNavegacao.Tab = 1: TxtDocumento.SetFocus
        Exit Sub
    End If
    Set TblConsExist = Nothing
    '************************************************************************************************************************
    '************************************************************************************************************************
    '************************************************************************************************************************
    If (TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6") And TxtCfop <> "0000" And EmpresaFixa = "00" Then
        SQL = "SELECT SUM(IcmsBase) + SUM(IcmsIsento) + SUM(IcmsOutras)+ SUM(IcmsSt)  + SUM(IpiCredito) AS Contabil"
        SQL = SQL + " FROM EstGemsFiscaisTmp "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If MVal(TxtPautaFiscal) <> 0 Then
            ValorContabilTeste = TblCons("Contabil") - MVal(TxtPautaFiscal) + MVal(TxtBaseIcms)
        Else
            ValorContabilTeste = TblCons("Contabil")
        End If
        If MVal(TxtValorContabil) <> ValorContabilTeste Then
            Ms = "VALOR CONTABIL NOTA R$ " + TxtValorContabil + Chr(13)
            MascTip = "999999#.##": MascCpo = TblCons("Contabil") - MVal(TxtPautaFiscal) + MVal(TxtBaseIcms): Mascara
            Ms = Ms + "VALOR CONTABIL FISCAIS R$ " + MascRet + Chr(13) + Chr(13) + Chr(13)
            Ms = Ms + "NÃO CONFERE -  VERIFIQUE !!!"
            MsgBox Ms, vbExclamation, "Atenção  ! ! !"
            Msg = MsgBox("Deseja continuar com esta difereça ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
            If Msg = vbNo Then
                TabNavegacao.Tab = 1
                TxtValorContabil.SetFocus
                Exit Sub
            End If
        End If
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '********************************************* APLICACAO ********************************************************************
    '****************************************************************************************************************************
     If TxtTipoGems = "3" Or TxtTipoGems = "4" Then
        SQL = " SELECT SUM(I.Total) AS Total" + Chr(13)
        SQL = SQL + " FROM  EstGemsItemTmp I,CadProduto P,CompraAlmoxSetor S" + Chr(13)
        SQL = SQL + " WHERE I.Produto = P.Codigo" + Chr(13)
        SQL = SQL + " AND   P.Setor   = S.Setor" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TotalAmox = TblCons("Total")
        Set TblCons = Nothing
        If TotalAmox <> 0 Then AplicacaoObrigatoria = True
    End If
    '****************************************************************************************************************************
    If TxtTipoMovimento <> "000" And (TxtTipoGems = "1" Or TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "6") Then
        If AplicacaoObrigatoria = True Then
            SQL = "SELECT COUNT(*) FROM EstGemsAplicacaoTmp WHERE Valor > 0 " + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) = 0 Then
                MsgBox "GRUPO CONTABIL IGUAL A (3) OU PRODUTO DE ALMOXARIFADO" + Chr(13) + Chr(13) + "                OBRIGATÓRIO TER APLICAÇÃO", vbExclamation, "Atenção  ! ! !"
                TabNavegacao.Tab = 3
                CmdAplicacao(0).SetFocus
                Exit Sub
            End If
        End If
    End If
    If TxtTipoGems = "1" Then
        If PagarObrigatorio = True Then
            SQL = "SELECT Count(*) FROM EstGemsPagarTmp "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons(0) = 0 Then
                FraPagarPrincipal.Enabled = True
                MsgBox "OBRIGATÓRIO TER PAGAR", vbExclamation, "Atenção  ! ! !"
                TabNavegacao.Tab = 4
                TxtGridPagar(0).SetFocus
                Exit Sub
            End If
        End If
    End If
    '****************************************************************************************************************************
    If Opcao = "M" Then GoTo 1000
    If TxtTipoGems = "1" And PagarObrigatorio = True Then
        SQL = "SELECT Sum(Valor) FROM EstGemsPagarTmp "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Int(Abs(MVal(TblCons(0)) - Abs(MVal(TxtValorTotal) + MVal(TxtDespDiversas) + MVal(TxtDespDiversasTr))) * 100) > 0.01 Then
            Ms = "TOTAL DO PAGAR  NÃO CONFERE COM O VALOR TOTAL" + Chr(13) + Chr(13)
            MascTip = "999999#,##": MascCpo = MVal(TxtValorTotal) + MVal(TxtDespDiversas) + MVal(TxtDespDiversasTr) - TotalDescDupl: Mascara: VrTotal = MascRet
            MascTip = "999999#,##": MascCpo = MStr(TblCons(0)): Mascara: VrParcela = MascRet
            Ms = Ms + "VALOR TOTAL :" + VrTotal + "             TOTAL PARCELAS : " + VrParcela
            Me.Hide
            MsgBox Ms, vbExclamation, "Atenção  ! ! !"
            Me.Show
            DoEvents
            TabNavegacao.Tab = 4
            If Opcao = "M" Then Exit Sub
            TxtGridPagar(0).SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    If TxtRegistro = "" Then TabNavegacao.Tab = 0: TxtRegistro.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    If TxtData = "" Then TabNavegacao.Tab = 0: TxtData.SetFocus: Exit Sub
    'If TxtPrazo = "" Then TabNavegacao.Tab = 0: TxtPrazo.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TabNavegacao.Tab = 0: TxtEmpresa.SetFocus: Exit Sub
    If TxtTipoGems = "" Then TabNavegacao.Tab = 0: TxtTipoGems.SetFocus: Exit Sub
    If TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "3" Or TxtTipoGems = "5" Or TxtTipoGems = "6" Then
        If TxtEmpresaEntrada = "" Then TabNavegacao.Tab = 0: TxtEmpresaEntrada.SetFocus: Exit Sub
    End If
    If TxtTipoGems = "2" Or TxtTipoGems = "4" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        If TxtEmpresaSaida = "" Then TabNavegacao.Tab = 0: TxtEmpresaSaida.SetFocus: Exit Sub
    End If
    'If TxtLocal = "" Then TabNavegacao.Tab = 0: TxtLocal.SetFocus: Exit Sub
    'If TxtPedido = "" Then TabNavegacao.Tab = 0: TxtPedido.SetFocus: Exit Sub
    'If TxtConferidoOk = "" Then TabNavegacao.Tab = 0: TxtConferidoOk.SetFocus: Exit Sub
    'If TxtEtiquetaOk = "" Then TabNavegacao.Tab = 0: TxtEtiquetaOk.SetFocus: Exit Sub
    'If TxtEstoqueOk = "" Then TabNavegacao.Tab = 0: TxtEstoqueOk.SetFocus: Exit Sub
    'If TxtEstoqueFiscalOk = "" Then TabNavegacao.Tab = 0: TxtEstoqueFiscalOk.SetFocus: Exit Sub
    'If TxtPagarOk = "" Then TabNavegacao.Tab = 0: TxtPagarOk.SetFocus: Exit Sub
    'If TxtReceberOk = "" Then TabNavegacao.Tab = 0: TxtReceberOk.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* CONTABIL 2 *******************************************************************
    '****************************************************************************************************************************
    If TxtTipoGems = "1" Or TxtTipoGems = "2" Then
        If ChkGareNaoCalc.Value = 0 And Right(LblDocumentoEmitenteDescricao, 2) <> EmpresaUF Then
           If MVal(TxtGareValor) = 0 And MVal(TxtGnreValor) = MVal(MRight(TxtGareValor.ToolTipText, "R$ = ")) Then GoTo 500
           If MVal(TxtGareValor) = 0 And MVal(TxtGnreValor) <> 0 Then TabNavegacao.Tab = 1: TxtGareValor.SetFocus: Exit Sub
           If MVal(TxtGareValor) = 0 And MVal(TxtGnreValor) <> 0 Then TabNavegacao.Tab = 1: TxtGareValor.SetFocus: Exit Sub
           If MVal(TxtGareValor) = 0 And MVal(TxtGnreValor) <> 0 Then TabNavegacao.Tab = 1: TxtGareValor.SetFocus: Exit Sub
           If MVal(TxtGareValor) <> 0 Or MVal(TxtGnreValor) <> 0 Then
              If TxtGnreData = "" And Right(LblDocumentoEmitenteDescricao, 2) <> EmpresaUF Then TabNavegacao.Tab = 1: TxtGnreData.SetFocus: Exit Sub
           End If
        End If
    End If
    If Right(LblDocumentoEmitenteDescricao, 2) = EmpresaUF Then
       TxtGareValor = ""
       TxtGnreValor = ""
       TxtGnreData = ""
    End If
500
    '****************************************************************************************************************************
    If Not (TxtTipoGems = "1" Or TxtTipoGems = "6") Then
        '************************************************************************************************************************
        If TxtEmpresaEntrada = "" Then TxtEmpresaEntrada = EmpresaBasica
        If TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
            SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresaEntrada + AspTip
        Else
            If EmpresaAlmox <> TxtEmpresaSaida Then
                SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresaSaida + AspTip
            Else
                SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr("01")
            End If
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        CnpjEmp = TblCons("Cnpj")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + MSqlStr(CnpjEmp) + " ORDER BY Tipo,Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtDocumentoEmitente = TblCons("Codigo")
        TxtDocumentoCnpjCpf = CnpjEmp
        Set TblCons = Nothing
    End If
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 1: TxtTipoMovimento.SetFocus: Exit Sub
    If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
        If TxtTipoMovimentoPg = "" And TxtTipoMovimentoPg.Visible = True Then TabNavegacao.Tab = 1: TxtTipoMovimentoPg.SetFocus: Exit Sub
        If TxtCf = "" Then TabNavegacao.Tab = 1: TxtCf.SetFocus: Exit Sub
    End If
    If TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6" Then
        If TxtDocumento = "" Then TabNavegacao.Tab = 1: TxtDocumento.SetFocus: Exit Sub
        'If TxtDocumentoSerie = "" Then TabNavegacao.Tab = 1: TxtDocumentoSerie.SetFocus: Exit Sub
        If TxtDocumentoEspecie = "" Then TabNavegacao.Tab = 1: TxtDocumentoEspecie.SetFocus: Exit Sub
        If TxtDocumentoData = "" Then TabNavegacao.Tab = 1: TxtDocumentoData.SetFocus: Exit Sub
    End If
    If TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6" Then
        If TxtDocumentoEspecie = "CT" And MVal(TxtSegFrete) = 0 Then TabNavegacao.Tab = 1: TxtSegFrete.SetFocus: Exit Sub
        If TxtDocumentoEmitente = "" Then TabNavegacao.Tab = 1: TxtDocumentoEmitente.SetFocus: Exit Sub
        If TxtDocumentoCnpjCpf = "" Then TabNavegacao.Tab = 1: TxtDocumentoCnpjCpf.SetFocus: Exit Sub
        If MVal(TxtTipoMovimento) = 0 Then TabNavegacao.Tab = 1: TxtTipoMovimento.SetFocus: Exit Sub
        If TxtTipoGems <> "2" Then
            If MVal(TxtTipoMovimentoPg) = 0 Then
               If TxtTipoMovimentoPg.Visible = False Then
                   MsgBox " Tipo de Pagamento não pode ser ZERADO", vbCritical, "Atenção  ! ! !"
               Else
                   TabNavegacao.Tab = 1: TxtTipoMovimentoPg.SetFocus: Exit Sub
               End If
            End If
        End If
        If TxtCfop = "" Then TabNavegacao.Tab = 1: TxtCfop.SetFocus: Exit Sub
        If TxtIpi = "" Then TabNavegacao.Tab = 1: TxtIpi.SetFocus: Exit Sub
        If TxtIcms = "" Then TxtIcms = "0,00"
        If TxtIcmsDevido = "" Then TxtIcmsDevido = "0,00"
        If TxtIcmsSt = "" Then TxtIcmsSt = "0,00"
        If TxtSegFrete = "" Then TxtSegFrete = "0,00"
        If TxtDespAces = "" Then TxtDespAces = "0,00"
        If TxtDesconto = "" Then TxtDesconto = "0,00"
        If TxtDescontoProduto = "" Then TxtDescontoProduto = "0,00"
        If TxtDespDiversas = "" Then TxtDespDiversas = "0,00"
        If TxtDespDiversasTr = "" Then TxtDespDiversasTr = "0,00"
        If TxtBaseIpi = "" Then TxtBaseIpi = "0,00"
        If TxtBaseIcms = "" Then TxtBaseIcms = "0,00"
        If TxtIcmsBaseFonte = "" Then TxtIcmsBaseFonte = "0,00"
        If TxtPautaFiscal = "" Then TxtPautaFiscal = "0,00"
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            If Receber = True And MVal(TxtAReceber) = 0 Then
                TabNavegacao.Tab = 1: TxtAReceber.SetFocus: Exit Sub
            End If
        Else
            If Receber = True And TxtAReceber = "" Then
                TabNavegacao.Tab = 1: TxtAReceber.SetFocus: Exit Sub
            End If
            If TxtAReceber = "" Then TxtAReceber = "0,00"
        End If
    End If
    If TxtTipoGems = "3" Then
        If TxtDocumentoEmitente = "" Then TabNavegacao.Tab = 1: TxtDocumentoEmitente.SetFocus: Exit Sub
        If TxtDocumentoCnpjCpf = "" Then TabNavegacao.Tab = 1: TxtDocumentoCnpjCpf.SetFocus: Exit Sub
        If TxtCfop = "" Then TabNavegacao.Tab = 1: TxtCfop.SetFocus: Exit Sub
        If TxtIpi = "" Then TabNavegacao.Tab = 1: TxtIpi.SetFocus: Exit Sub
        If TxtIcms = "" Then TxtIcms = "0,00"
        If TxtIcmsDevido = "" Then TxtIcmsDevido = "0,00"
        If TxtIcmsSt = "" Then TabNavegacao.Tab = 1: TxtIcmsSt.SetFocus: Exit Sub
        If TxtBaseIpi = "" Then TabNavegacao.Tab = 1: TxtBaseIpi.SetFocus: Exit Sub
        If TxtBaseIcms = "" Then TabNavegacao.Tab = 1: TxtBaseIcms.SetFocus: Exit Sub
        If TxtIcmsBaseFonte = "" Then TxtIcmsBaseFonte = "0,00"
        If TxtPautaFiscal = "" Then TxtPautaFiscal = "0,00"
        If TxtAReceber = "" Then TxtAReceber = "0,00"
    End If
    '****************************************************************************************************************************
    '********************************************* CREDITO ORTOGADO *************************************************************
    '****************************************************************************************************************************
    If Not (Left(TxtCfop, 1) <= "2" And Right(TxtCfop, 3) = "601") Then GoTo 1000
    '****************************************************************************************************************************
    '********************************************* SOMENTE CREDITO DE ICMS ******************************************************
    '****************************************************************************************************************************
    If Not (Left(TxtCfop, 1) <= "2" And Right(TxtCfop, 3) = "604") Then
        If TxtValorContabil = "" Then TabNavegacao.Tab = 1: TxtValorContabil.SetFocus: Exit Sub
        If TxtValorTotal = "" Then TabNavegacao.Tab = 1: TxtValorTotal.SetFocus: Exit Sub
    End If
    'If TxtObservacao = "" then  TabNavegacao.Tab = 1 : TxtObservacao.SetFocus: Exit Sub
    'If TxtContabilCalcular = "" Then TabNavegacao.Tab = 1: TxtContabilCalcular.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    'If TxtFreteItem = "" Then TabNavegacao.Tab = 1: TxtFreteItem.SetFocus: Exit Sub
    'If TxtFreteNota = "" Then TabNavegacao.Tab = 1: TxtFreteNota.SetFocus: Exit Sub
    'If TxtFreteAliquota = "" Then TabNavegacao.Tab = 1: TxtFreteAliquota.SetFocus: Exit Sub
    'If TxtDespAcesItem = "" Then TabNavegacao.Tab = 1: TxtDespAcesItem.SetFocus: Exit Sub
    'If TxtDespAcesAliquota = "" Then TabNavegacao.Tab = 1: TxtDespAcesAliquota.SetFocus: Exit Sub
    'If TxtDescontoItem = "" Then TabNavegacao.Tab = 1: TxtDescontoItem.SetFocus: Exit Sub
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4 ******************************************************************
    '****************************************************************************************************************************
    If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
        '************************************************************************************************************************
        '***************************************** PAGAR 5 **********************************************************************
        '************************************************************************************************************************
    End If
    If TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6" Then
        '************************************************************************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        'If TxtFiscaisCalcular = "" Then TabNavegacao.Tab = 5: TxtFiscaisCalcular.SetFocus: Exit Sub
        'If TxtObservacaoFiscal = "" Then TabNavegacao.Tab = 5: TxtObservacaoFiscal.SetFocus: Exit Sub
         If TxtRegFiscal = "" Or MVal(TxtRegFiscal) <> 0 Then TxtRegFiscal = TxtEmpresa + Format(TxtData, "MMYY") + Right(TxtRegistro, 4)
    End If
    '****************************************************************************************************************************
    '********************************************* SOMENTE CREDITO DE ICMS ******************************************************
    '****************************************************************************************************************************
    If Right(TxtCfop, 3) = "604" Then
        '************************************************************************************************************************
        '***************************************** GEMS SEM PRODUTO *************************************************************
        '************************************************************************************************************************
        SQL = " SELECT Count(*)  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 And MVal(TxtValorTotal) = 0 Then
            Set TblCons = Nothing
            BotaoGravarOk = True
            If Not (TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8") Then
                TabNavegacao.Tab = 1: TxtIcms.SetFocus: Exit Sub
            End If
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4100% **************************************************************
    '****************************************************************************************************************************
    If TxtTipoGems = "1" Or TxtTipoGems = "4" Or TxtTipoGems = "6" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        SQL = " SELECT SUM(Percentual) AS Percentual FROM  EstGemsAplicacaoTmp " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons("Percentual") = 0 Or Int(TblCons("Percentual") + 0.009) = 100) Then
            Set TblCons = Nothing
            MsgBox "Aplicações não fechado em 100%", vbCritical, "Atenção  ! ! !"
            TabNavegacao.Tab = 3
            TxtGridAplicacao(0).SetFocus
            Exit Sub
        End If
        Set TblCons = Nothing
    End If
1000
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
    If Opcao = "I" Or Opcao = "A" Then
        If Not (TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8") Then
            '********************************************************************************************************************
            SQL = "SELECT Cfop FROM EstGemsFiscaisTmp "
            SQL = SQL + " WHERE "
            SQL = SQL + " Cfop NOT IN (SELECT Codigo FROM LivCfop) "
            SQL = SQL + " GROUP BY Cfop "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Ms = ""
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                If Ms = "" Then Ms = "CFOP Não Cadastrado" + Chr(13) + Chr(13)
                While Not (TblCons.EOF)
                    Ms = Ms + "         " + TblCons("Cfop") + Chr(13)
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            If Ms <> "" Then
                MsgBox Ms, vbExclamation, "Atenção ! ! !"
                TabNavegacao.Tab = 5
                TxtGridFiscais(0).SetFocus
                Exit Sub
            End If
        End If
        If TxtConferidoOk <> "X" Then
            Msg = MsgBox("Deseja marcar como conferido esta GEMS ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
            If Msg = vbYes Then
                TxtConferidoOk = "X"
            End If
        End If
    End If
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TxtRegistro.Visible = False Then Exit Sub
    If TxtRegistro = "" Then
        If TxtRegistro.Enabled = True Then
           TabNavegacao.Tab = 0: TxtRegistro.SetFocus
           Exit Sub
        End If
        If TxtRegistro.Enabled = False Then
           TabNavegacao.Tab = 0
           Exit Sub
        End If
    End If
    If TxtData = "" Then
        TabNavegacao.Tab = 0
        TxtData.SetFocus
        Exit Sub
    End If
    If TxtTipoGems = "" Then
        TabNavegacao.Tab = 0
        TxtTipoGems.SetFocus
        Exit Sub
    End If
    If TabNavegacao.Tab = 1 Then
        TestaGnre
        Exit Sub
    End If
    If TabNavegacao.Tab = 2 Then
        If FraProdutoPrincipal.Enabled = True And CmdProduto(0).Visible = True Then
            If CmdProduto(0).Enabled = True Then CmdProduto(0).SetFocus: Exit Sub
        Else
            TabNavegacao.Tab = 0: Exit Sub
        End If
    End If
    If TabNavegacao.Tab = 3 Then
        If FraAplicacaoPrincipal.Enabled = True And CmdAplicacao(0).Visible = True Then
            If CmdAplicacao(0).Enabled = True Then CmdAplicacao(0).SetFocus: Exit Sub
        Else
            TabNavegacao.Tab = 0: Exit Sub
        End If
    End If
    If TabNavegacao.Tab = 4 Then
        If TxtTipoGems <> "1" Then TabNavegacao.Tab = 0: Exit Sub
'        If FraPagarPrincipal.Enabled = True And CmdPagar(0).Visible = True Then
'            If CmdPagar(0).Enabled = True Then CmdPagar(0).SetFocus: Exit Sub
'        Else
'            TabNavegacao.Tab = 0: Exit Sub
'        End If
    End If
    If TabNavegacao.Tab = 5 Then
        If FraFiscaisPrincipal.Enabled = True And CmdFiscais(0).Visible = True Then
            If CmdFiscais(0).Enabled = True Then CmdFiscais(0).SetFocus: Exit Sub
        Else
            TabNavegacao.Tab = 0: Exit Sub
        End If
    End If
    If TabNavegacao.Tab = 0 And Opcao = "A" And CmdOkEfetivar.Visible = True Then
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If TabNavegacao.Tab = 6 Then
       TxtImportacao.SetFocus: Exit Sub
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    SalvarArquivoOk = ""
    SalvarArquivoOkDesc = ""
    FraTrocaRegistro.Visible = False
    CalculoAutomatico = False
    If Button.Key = "CmdIncluir" Or Button.Key = "CmdAlterar" Or Button.Key = "CmdEfetivar" Then
        CmdDisplay.Visible = True
        CmdSalvar.Visible = True
        DoEvents
        CmdCalcular.Visible = True
        If IntegracaoTerceiros = True Then CmdCalcular.Visible = False
        DoEvents
        CmdOkEfetivar.Visible = True
        DoEvents
        BotaoReSize = True
    Else
        CmdDisplay.Visible = False
        CmdSalvar.Visible = False
        DoEvents
        CmdCalcular.Visible = False
        DoEvents
        CmdOkEfetivar.Visible = False
        DoEvents
    End If
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdDuplicar" Then
        Opcao = "D"
        Desativa_Botao
        Gravar.Caption = "&Duplicar"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdEfetivar" Then
        FraTrocaRegistro.Visible = True
        Opcao = "M"
        Desativa_Botao
        Gravar.Caption = "&Alterar efetivação"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        TabNavegacao.Tab = 0
        DoEvents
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
        OptPedido.Visible = True
        OptEmitente.Visible = True
        OptRegistroIncompleta.Visible = True
        OptEmitenteIncompleta.Visible = True
        OptNaoConferido.Visible = True
        CmdConferidoGeral.Visible = Fisco
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Unload Me
        On Error Resume Next
        Unload FrmEstRelGems
        Unload FrmEstRelGemsProd
        FrmEstRelGems.Show
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridEstGems.Show
    End If
    If Button.Key = "CmdPedido" Then
        FrmEstGemsPedido.Show
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdSobre" Then
        HelpHtm = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Htm"
        FrmHelpHtm.Show
        Exit Sub
    End If
    If Button.Key = "CmdReSize" Then
        Me.Width = Me.Width * 1.1
        Me.Height = Me.Height * 1.1
        Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    End If
    SalvarArquivoOk = Opcao
    SalvarArquivoOkDesc = Gravar.Caption
    If IntegracaoTerceiros = True Then CmdCalcular.Visible = False
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    If MVal(EmpresaFixa) = 0 Then Calcular
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM EstGems WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblEstGems = AbreTabela.SqlSELECT(SQL)
            If Not (TblEstGems.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção  ! ! !"
                TabNavegacao.Tab = 0: TxtRegistro.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    OptRegistro_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdConferidoGeral_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub CmdConferidoGeral_Click()
    Me.Hide
    Msg = MsgBox("Deseja realmente Calcular e Conferir GEMS Automaticamente" + " ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbNo Then Exit Sub
    CalculoAutomatico = True
    Transfer = "": Me.Hide
    FrmSelDataPeriodo.Show 1
    CmdConferidoGeralOk
End Sub
Private Sub CmdConferidoGeralOk()
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    If Transfer = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = Left(Transfer, 10): Mascara: DtIni = MascRetSql
    MascTip = "##/##/####": MascCpo = Right(Transfer, 10): Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Value = 0
    Navega.Min = 0
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM EstGems WHERE Data BETWEEN " + DtIni + " AND " + DtFin + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND (TipoGems = " + MSqlStr("1") + "  OR (TipoGems = " + MSqlStr("2") + " AND EmpresaEntrada = " + MSqlStr(EmpresaBasica) + ") OR TipoGems = " + MSqlStr("6") + ")" + Chr(13)
    SQL = SQL + " AND Contabilcalcular = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND UsuarioCadastro IS NOT NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            MsgBox "Não há registro nesta Data desta Empresa...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND (TipoGems = " + MSqlStr("1") + "  OR (TipoGems = " + MSqlStr("2") + " AND EmpresaEntrada = " + MSqlStr(EmpresaBasica) + ") OR TipoGems = " + MSqlStr("6") + ")" + Chr(13)
    SQL = SQL + " AND Contabilcalcular = " + MSqlStr("X") + Chr(13)
    SQL = SQL + " AND UsuarioCadastro IS NOT NULL"
    SQL = SQL + " ORDER BY Registro"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    Opcao = "A"
    TabNavegacao.Tab = 0
    FraPrincipal.Enabled = False
    While Not (TblEstGems.EOF)
        Ler_Tabela
        '************************************************************************************************************************
        CmdProduto_Click (2)
        '************************************************************************************************************************
        TxtContabilCalcular = "X"
        TxtFiscaisCalcular = "X"
        TxtConferidoOk = "X"
        '************************************************************************************************************************
        Calcular
        If TxtRegFiscal = "" Or MVal(TxtRegFiscal) <> 0 Then TxtRegFiscal = TxtEmpresa + Format(TxtData, "MMYY") + Right(TxtRegistro, 4)
        DoEvents
        Gravar_Tabela
        DoEvents
        Navega.Value = Navega.Value + 1
        '************************************************************************************************************************
        TblEstGems.MoveNext
    Wend
    Set TblEstGems = Nothing
    Unload Me
End Sub
Private Sub CmdConferido_Click()
    DoEvents
    Calcular
    TxtConferidoOk = "X"
    DoEvents
    Gravar_Tabela
    DoEvents
    If TblEstGems.EOF Then Navega.Value = Navega.Max: Exit Sub
    TblEstGems.MoveNext
    If TblEstGems.EOF Then Navega.Value = Navega.Max: Exit Sub
    Ler_Tabela
    DoEvents
    NavegaPosicao 1
End Sub
Private Sub CmdConferido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub CmdDisplay_Click()
    If Opcao = "I" Or Opcao = "A" Then CmdSalvar_Click
    Screen.MousePointer = vbHourglass
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "EstGems.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de GEMS"
    Imprimir.SelectionFormula = " {EstGems.Registro} = " + Chr(34) + TxtRegistro + Chr(34)
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdSalvar_Click()
    Screen.MousePointer = vbHourglass
        Set TblCons = Nothing
        FraDesconto.Visible = False
        If TxtGridProduto(0) <> "" Then
            MsgBox UCase("Passe a alteração nos produtos ..."), , UCase("Atenção !!!")
            TabNavegacao.Tab = 2
            TxtGridProduto(0).SetFocus
            Exit Sub
        End If
        If TxtGridPagar(0) <> "" Then
            MsgBox UCase("Passe a alteração nos pagar ..."), , UCase("Atenção !!!")
            TabNavegacao.Tab = 4
            TxtGridProduto(0).SetFocus
            Exit Sub
        End If
        SalvarArquivo = True
        Gravar_Tabela
        SalvarArquivo = False
        '************************************************************************************************************************
        Opcao = "A"
        Gravar.Caption = "&Alterar"
        '************************************************************************************************************************
        MsgBox UCase("Salvo até o momento ..."), vbExclamation, "GEMS NUM  :  " + TxtRegistro
        Screen.MousePointer = 0
        On Error Resume Next
        If TabNavegacao.Tab = 0 Then TxtRegistro.SetFocus
        If TabNavegacao.Tab = 1 Then TxtDocumentoCnpjCpf.SetFocus
        If TabNavegacao.Tab = 2 Then CmdProduto(0).SetFocus
        If TabNavegacao.Tab = 3 Then CmdAplicacao(0).SetFocus
        If TabNavegacao.Tab = 4 Then CmdPagar(0).SetFocus
        If TabNavegacao.Tab = 5 Then CmdFiscais(0).SetFocus
End Sub
Private Sub Gravar_Click()
    If IntegracaoTerceiros = True Then GoTo 10
    If VerificacaoContabil = True Then
        Unload Me
        Exit Sub
    End If
    If Opcao = "E" Then
        If TxtEstoqueOk = "X" Or TxtEstoqueFiscalOk = "X" Or TxtPagarOk = "X" Or TxtReceberOk = "X" Then
            MsgBox UCase(MCenterSt("Não pode ser Excluido - Efetivado no Estoque ou Pagar ou Receber", 60)), vbExclamation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
    If (TxtTipoGems = "1" Or TxtTipoGems = "4") And MVal(TxtValorContabil) > 0 And TxtTipoMovimento <> "000" Then
        SQL = "SELECT Sum(Fator) AS FatorTotal FROM EstGemsAplicacaoTmp "
        SQL = SQL + "WHERE "
        SQL = SQL + "Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If MVal(TblCons("FatorTotal")) = 0 And MVal(TxtValorContabil) <> 0 Then
            MsgBox "Obrigatório existir Aplicação !!! ", vbExclamation, "Atenção  ! ! !"
            TabNavegacao.Tab = 3
            TxtGridAplicacao(0).SetFocus
            AplicacaoOk = True
            Gravar.Enabled = False
            Exit Sub
        End If
        Set TblCons = Nothing
    End If
    Screen.MousePointer = vbHourglass
    If Opcao = "I" Then
        If MVal(EmpresaFixa) = 0 Then Calcular
    End If
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
10
    Limpa_Campos
    Gravar.Enabled = False
    If VerificacaoContabil = True Then
        Unload Me
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Trim(SalvarArquivoOk) <> "" Then
        Opcao = SalvarArquivoOk
        Gravar.Caption = SalvarArquivoOkDesc
    End If
    '****************************************************************************************************************************
    If TxtRegistro.Visible = True Then
        TabNavegacao.Tab = 0
        DoEvents
        TxtRegistro.SetFocus
    End If
    Screen.MousePointer = 0
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblEstGems.MoveFirst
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
    NavegaPosicao -1
    TblEstGems.MovePrevious
    NavegaPosicao -1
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
    If TblEstGems.EOF Then Exit Sub
    TblEstGems.MoveNext
    If TblEstGems.EOF Then Exit Sub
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
    Navega.Value = Navega.Max
    TblEstGems.MoveLast
    Navega.Value = Navega.Max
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
    TblEstGems.MoveFirst
    TblEstGems.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DtIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM EstGems WHERE Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
        Navega.Min = 0
        Navega.Value = 1
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " ORDER BY Registro"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    On Error Resume Next
    Proximo.SetFocus
End Sub
Private Sub OptRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptPedido_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DtIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " ORDER BY Pedido"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptPedido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptEmitente_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DtIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " ORDER BY DocumentoEmitente"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEmitente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptRegistroIncompleta_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DtIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM EstGems WHERE Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND DocumentoEmitente IS NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
        Navega.Min = 0
        Navega.Value = 1
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND DocumentoEmitente IS NULL"
    SQL = SQL + " ORDER BY Registro"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptRegistroIncompleta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptEmitenteIncompleta_Click()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DtIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND DocumentoEmitente IS NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND DocumentoEmitente IS NULL"
    SQL = SQL + " ORDER BY DocumentoEmitente"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEmitenteIncompleta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNaoConferido_Click()
    OptNaoConferidoSel
End Sub
Private Sub OptNaoConferidoSel()
    If Fisco = True Then CmdConferido.Visible = True
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    DtIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
    '****************************************************************************************************************************
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND ConferidoOk IS NULL"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        If TblCons(0) > 0 Then Navega.Max = TblCons(0)
        If TblCons(0) = 0 Then
            MsgBox "Não há registro sem pedidos para ser consultado...", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            Ativa_Botao
            Screen.MousePointer = 0
            Exit Sub
        End If
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM EstGems WHERE  Data BETWEEN " + DtIni + " AND " + DtFin
    SQL = SQL + " AND Empresa = " + MSqlStr(EmpresaBasica)
    SQL = SQL + " AND ConferidoOk IS NULL"
    SQL = SQL + " ORDER BY Registro"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptNaoConferido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If VerificacaoContabil = True Then Exit Sub
    TxtRegistro.ToolTipText = ""
    If Opcao = "" Then Exit Sub
    If Opcao = "I" And TxtRegistro = "" Then
        SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaBasica)
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If TblEstGems.EOF Then
            TxtRegistro = EmpresaBasica + "000001"
            GoTo 1000
        End If
        If Opcao = "I" Then
            If IsNull(TblEstGems("Registro")) Then
                TxtRegistro = EmpresaBasica + "000001"
            Else
                TxtRegistro = CStr(Val(TblEstGems("Registro")) + 1)
            End If
        End If
        If Not (Opcao = "I" Or Opcao = "A") Then
           TxtRegistro = MVal(TblEstGems("Registro"))
        End If
   End If
   If Opcao = "A" Then
       TxtRegistro.ToolTipText = "Click para trazer o Ultimo Registro desta Empresa"
   End If
1000
    If MVal(TxtRegistro) <> 0 Then
        TxtRegistro = PFormat(TxtRegistro, "################")
    End If
    MensStatusBar "[F1]-Grid  [F5]-Grid Itens"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_Click()
        If Opcao = "A" Then
            SQL = "SELECT MAX(Registro) FROM EstGems WHERE Empresa = " + MSqlStr(EmpresaBasica)
            Set TblEstGems = AbreTabela.SqlSELECT(SQL)
            If Not (TblEstGems.EOF) Then
                TxtRegistro = TblEstGems(0)
            End If
            Set TblEstGems = Nothing
            TxtRegistro.SelStart = 0
            TxtRegistro.SelLength = Len(TxtRegistro)
            TxtRegistro.BackColor = &H80000016
        End If
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If VerificacaoContabil = True Then Exit Sub
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF5 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        If KeyCode = vbKeyF1 Then FrmGridEstGems.Show
        If KeyCode = vbKeyF5 Then FrmGridEstGemsItem.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        If VerificacaoContabil = True Then KeyAscii = 0: Exit Sub
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "I" Or (Opcao = "A" And TxtConferidoOk = "") Then
            TxtContabilCalcular = "X"
            TxtFiscaisCalcular = "X"
            If CaminhoOracle <> "MIALICH" Then TxtPagarCalcular = "X"
            TxtFreteItem = ""
            TxtFreteNota = ""
        End If
        If TxtDocumentoCnpjCpf.Enabled = True And TxtDocumentoCnpjCpf.Visible = True Then
            If Opcao = "A" Then TabNavegacao.Tab = 1: TxtDocumentoCnpjCpf.SetFocus: DoEvents: Exit Sub
        End If
        
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRegistro = "" Then Exit Sub
    '****************************************************************************************************************************
    If Transfer = "SIMILAR" Then
       Transfer = ""
       TxtRegistro = ""
       TabNavegacao.Tab = 0
       TxtRegistro.SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    If TxtRegistro = "" Then Exit Sub
    '****************************************************************************************************************************
    Okk = False
    If TxtUsuarioCadastro = "" Then Okk = True
    If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And (TxtEmpresaEntrada = "48" Or TxtEmpresaSaida = "48") Then Okk = False
    If Okk = True Then
        TxtUsuarioCadastro = UsuarioOracle
    End If
    '****************************************************************************************************************************
    If VerificacaoContabil = False Then
        MascTip = "################": MascCpo = TxtRegistro: Mascara: TxtRegistro = EmpresaBasica + Mid(MascRet, 3)
    End If
    If TxtLocal = "" Then TxtLocal = "000" + EmpresaBasica: DescricaoLocal
    '****************************************************************************************************************************
    If Opcao = "I" Then CriarTabelaTmp
    '****************************************************************************************************************************
    LblNavegacaoDescricao
    SQL = "SELECT Registro,TipoGems ,EmpresaSaida, Empresa, EtiquetaOk, EstoqueOk,EstoqueFiscalOk, PagarOk, ReceberOk, UsuarioCadastro ,Observacao FROM EstGems WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    If Not (TblEstGems.EOF) Then
        If VerificacaoContabil = False Then
            If TblEstGems("Empresa") <> EmpresaBasica Then
                MsgBox "Não Cadastrado para esta Empresa", vbExclamation, "Atenção !!!"
                TabNavegacao.Tab = 0: TxtRegistro.SetFocus
                Exit Sub
            End If
        End If
        If Fisco = False And TblEstGems("TipoGems") = "8" Then
            MsgBox "Esta Gems é Responsabilidade do Depto Fiscal", vbExclamation, "Atenção !!!"
            TabNavegacao.Tab = 0: TxtRegistro.SetFocus
            Exit Sub
        End If
        '************************************************************************************************************************
        AlterarOk = False
        '************************************************************************************************************************
        If Opcao <> "I" Then
            If TblEstGems("UsuarioCadastro") <> UsuarioOracle Then
                SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
                Set TblUsu = AbreTabela.SqlSELECT(SQL)
                Nome = TblUsu("Nome")
                Set TblUsu = Nothing
                SQL = "SELECT * FROM MnuUsuario WHERE Usuario = " + AspTip + TblEstGems("UsuarioCadastro") + AspTip
                Set TblUsu = AbreTabela.SqlSELECT(SQL)
                Lider = "": If Not (IsNull(TblUsu("Lider"))) Then Lider = TblUsu("Lider")
                Substituto = "":  If Not (IsNull(TblUsu("Substituto"))) Then Substituto = TblUsu("Substituto")
                Suplente = "":  If Not (IsNull(TblUsu("Suplente"))) Then Suplente = TblUsu("Suplente")
                Set TblUsu = Nothing
                If InStr(Nome, "(DBA)") <> 0 Then AlterarOk = True: GoTo 1000
                If InStr(Nome, "(ADM)") <> 0 Then AlterarOk = True: GoTo 1000
                If UsuarioOracle = Lider Then AlterarOk = True: GoTo 1000
                If UsuarioOracle = Substituto Then AlterarOk = True: GoTo 1000
                If UsuarioOracle = Suplente Then AlterarOk = True: GoTo 1000
            Else
                AlterarOk = True
            End If
            If InStr(MNull(TblEstGems("Observacao")), "GERADO BASE SOLICITAÇÃO DE COMPRAS") <> 0 Then AlterarOk = True
1000
            '********************************************************************************************************************
            If TblEstGems("TipoGems") = "2" Then
                SQL = "SELECT EmpresaAlmox FROM CompraAlmoxSet"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    EmpresaAlmox = TblCons("EmpresaAlmox")
                End If
                If TblEstGems("EmpresaSaida") = EmpresaAlmox Then AlterarOk = True
                Set TblCons = Nothing
            End If
            '********************************************************************************************************************
            If AlterarOk = False Then
                Ms = "Esta Gems é de responsabilidade do usuário " + TblEstGems("UsuarioCadastro") + Chr(13) + Chr(13)
                Ms = Ms + "Somente " + TblEstGems("UsuarioCadastro")
                If Lider <> "" Then Ms = Ms + " ou " + Lider
                If Substituto <> "" Then Ms = Ms + " ou " + Substituto + " "
                If Suplente <> "" Then Ms = Ms + " ou " + Suplente + " "
                Ms = Ms + " poderá abri-la ..."
                MsgBox Ms, vbExclamation, "Atenção !!!"
                TabNavegacao.Tab = 0: TxtRegistro.SetFocus
                Exit Sub
            End If
        End If
        If Fisco = False Then
            If UsuarioOracle <> "LINNER" Then
                If Opcao = "E" Or Opcao = "A" Then
                    If (Not ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO")) And TblEstGems("EtiquetaOk") = "X") Or (TblEstGems("EstoqueOk") = "X" Or TblEstGems("EstoqueFiscalOk") = "X" Or TblEstGems("PagarOk") = "X" Or TblEstGems("ReceberOk") = "X") Then
                        MsgBox UCase("          Já Efetivado !!!") + Chr(13) + Chr(13) + "Não pode ser excluido ou alterado ...", vbExclamation, "Atenção !!!"
                        TabNavegacao.Tab = 0: TxtRegistro.SetFocus
                        Exit Sub
                    End If
                End If
            End If
        End If
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção  ! ! !"
            Limpa_Campos
            TabNavegacao.Tab = 0: TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Or Opcao = "M" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Or Opcao = "D" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "M" Or Opcao = "R" Or Opcao = "E" Or Opcao = "D" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TabNavegacao.Tab = 0: TxtRegistro.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtData_GotFocus()
    If TxtRegistro <> "" Then
        If Opcao = "I" Or (TxtData = "" Or MVal(TxtData) = 0) Then
            TxtData = CStr(TblWorkEmp("Data"))
        End If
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
        '************************************************************************************************************************
        If MVal(TxtData) <> 0 And DataEntrada <> TxtData Then
            If (Opcao = "I" Or Opcao = "A") Then
                If CDate(Format(TxtData, "MMYY")) <> CDate(Format(TblWorkEmp("Data"), "MMYY")) Then
                    MsgBox "Data de movimento obrigatório ser igual ao Mês do sistema ...", vbExclamation, "Atenção  ! ! !"
                    TxtData.SetFocus
                End If
            End If
        End If
        '************************************************************************************************************************
        SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
        Set TblUsu = AbreTabela.SqlSELECT(SQL)
        Nome = TblUsu("Nome")
        Set TblUsu = Nothing
        AlterarOk = False
        If InStr(Nome, "(DBA)") <> 0 Then AlterarOk = True: GoTo 1000
        If InStr(Nome, "(ADM)") <> 0 Then AlterarOk = True: GoTo 1000
        If CDate(Format(TxtData, "DDMMYY")) = CDate(Format(TblWorkEmp("Data"), "DDMMYY")) Then AlterarOk = True: GoTo 1000
1000
        If AlterarOk = False And (Opcao = "I" Or Opcao = "A") Then
            MsgBox "Data de movimento obrigatório ser igual a data do sistema ...", vbExclamation, "Atenção  ! ! !"
            TxtData.SetFocus
        End If
        '************************************************************************************************************************
        LblNavegacaoDescricao
    End If
End Sub
Private Sub TxtPrazo_GotFocus()
    TxtPrazo.SelStart = 0
    TxtPrazo.SelLength = Len(TxtPrazo)
    TxtPrazo.BackColor = &H80000016
End Sub
Private Sub TxtPrazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then CmdPagar(0).SetFocus
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPrazo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        '************************************************************************************************************************
        If Right(Trim(TxtPrazo), 1) = "*" Then
            TxtPagarCalcular = ""
        End If
        '************************************************************************************************************************
        If TxtPrazo = "" Then
            TxtPagarCalcular = ""
        End If
        '************************************************************************************************************************
        TabNavegacao.Tab = 5
        '************************************************************************************************************************
        Exit Sub
    End If
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = Asc("*") Or KeyAscii = Asc("*") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPrazo_LostFocus()
    TxtPrazo.BackColor = &H80000005
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtRegistro <> "" And TxtEmpresa = "" Then TxtEmpresa = EmpresaBasica
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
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
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        Set TblConsCep = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCep.EOF) Then
            LblEmpresaDescricao.Caption = TblCons("Nome") + "-" + TblConsCep("UF")
        End If
        Set TblConsCep = Nothing
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNovaEmpresa_GotFocus()
    If TxtRegistro <> "" And TxtNovaEmpresa = "" Then TxtNovaEmpresa = TxtEmpresa
    MensStatusBar "[F1]-Grid"
    TxtNovaEmpresa.SelStart = 0
    TxtNovaEmpresa.SelLength = Len(TxtNovaEmpresa)
    TxtNovaEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtNovaEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtNovaEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtNovaEmpresa
        FrmGridCadEmpresa.Show
    End If
End Sub
Private Sub TxtNovaEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Gravar.Caption = ""
        Gravar.Enabled = False
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNovaEmpresa_LostFocus()
    TxtNovaEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtNovaEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtNovaEmpresa: Mascara: TxtNovaEmpresa = MascRet
        DescricaoNovaEmpresa
    End If
End Sub
Private Sub DescricaoNovaEmpresa()
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtNovaEmpresa + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If Not (TblConsCep.EOF) Then
            MsgBox TblCons("Nome") + " " + TblCons("Fantasia")
            TrocarEmpresa
        End If
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtNovaEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtNovaEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TrocarEmpresa()
    If TxtNovaEmpresa <> TxtEmpresa Then
        If LblBloqueio.Visible = True Then
            MsgBox Chr(13) + "     NADA ALTERADO !!!", vbCritical, "REGISTRO COM BLOQUEIO FINAL"
            TxtNovaEmpresa = TxtEmpresa
            TxtRegistro.SetFocus
            Exit Sub
        End If
        '*************************************************************************************************************************
        SQL = "SELECT Registro FROM EstGems"
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND (EstoqueOK = " + MSqlStr("X") + " OR EstoqueFiscalOk = " + MSqlStr("X") + ")"
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If Not (TblEstGems.EOF) Then
            MsgBox Chr(13) + "EFETIVADO NO ESTOQUE !!!", vbCritical, "Atenção !!!"
            TxtRegistro.SetFocus
            Set TblEstGems = Nothing
            Exit Sub
        End If
        Set TblEstGems = Nothing
        '*************************************************************************************************************************
        SQL = "SELECT Processo FROM CapProcesso"
        SQL = SQL + " WHERE GemRegistro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND   PagamentoFlag <>  " + MSqlStr("00000000")
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If Not (TblEstGems.EOF) Then
            MsgBox Chr(13) + "PROCESSO PAGAR JÁ PAGO !!!", vbCritical, "Atenção !!!"
            TxtRegistro.SetFocus
            Set TblEstGems = Nothing
            Exit Sub
        End If
        Set TblEstGems = Nothing
        '*************************************************************************************************************************
        SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtNovaEmpresa)
        Set TblEstGems = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblEstGems("Registro")) Then
            NovoRegistro = EmpresaBasica + "000001"
        Else
            NovoRegistro = CStr(Val(TblEstGems("Registro")) + 1)
        End If
        MascTip = "################": MascCpo = NovoRegistro: Mascara: NovoRegistro = MascRet
        Ms = "Deseja realmente trocar a Empresa de " + TxtEmpresa + " para " + TxtNovaEmpresa + Chr(13)
        Ms = Ms + "    Registro : " + TxtRegistro + " para " + NovoRegistro
        Msg = MsgBox(Ms, vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbYes Then
            '********************************************************************************************************************
            Arquivo.BeginTrans
            '********************************************************************************************************************
            Titulo = Me.Caption
            '********************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '********************************************************************************************************************
            Me.Caption = "Trocando Empresa ..."
            '********************************************************************************************************************
            SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_EstGemsTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "CREATE TABLE " + "T" + UsuarioCodigo + "_EstGemsTmp AS SELECT * FROM EstGems WHERE  Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE  " + "T" + UsuarioCodigo + "_EstGemsTmp SET Empresa = " + MSqlStr(TxtNovaEmpresa)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE  " + "T" + UsuarioCodigo + "_EstGemsTmp SET EmpresaEntrada = " + MSqlStr(TxtNovaEmpresa) + " WHERE EmpresaEntrada = " + MSqlStr(Left(TxtRegistro, 2))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE  " + "T" + UsuarioCodigo + "_EstGemsTmp SET EmpresaSaida = " + MSqlStr(TxtNovaEmpresa) + " WHERE EmpresaSaida = " + MSqlStr(Left(TxtRegistro, 2))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE  " + "T" + UsuarioCodigo + "_EstGemsTmp SET Registro = " + MSqlStr(NovoRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "INSERT INTO EstGems SELECT * FROM " + "T" + UsuarioCodigo + "_EstGemsTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_EstGemsTmp"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Me.Caption = "Trocando Empresa ..."
            SQL = "UPDATE EstGems SET Empresa = " + MSqlStr(TxtNovaEmpresa) + " WHERE Registro = " + MSqlStr(NovoRegistro) + " AND Empresa = " + MSqlStr(TxtEmpresa)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Me.Caption = "Trocando Empresa Entrada ..."
            SQL = "UPDATE EstGems SET EmpresaEntrada = " + MSqlStr(TxtNovaEmpresa) + " WHERE Registro = " + MSqlStr(NovoRegistro) + " AND Empresa = " + AspTip + EmpresaEntrada + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Me.Caption = "Trocando Empresa Saida ..."
            SQL = "UPDATE EstGems SET EmpresaSaida = " + MSqlStr(TxtNovaEmpresa) + " WHERE Registro = " + MSqlStr(NovoRegistro) + " AND Empresa = " + AspTip + EmpresaSaida + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Me.Caption = "Zerando Registro Fiscal ..."
            SQL = "UPDATE EstGems SET RegFiscal = " + AspTip + "" + AspTip + " WHERE Registro = " + MSqlStr(NovoRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Me.Caption = "Trocando EstGemsItem ..."
            SQL = "UPDATE EstGemsItem SET Registro = " + MSqlStr(NovoRegistro) + " WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando EstGemsFiscais ..."
            SQL = "UPDATE EstGemsFiscais SET Registro = " + MSqlStr(NovoRegistro) + " WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando EstGemsPagar ..."
            SQL = "UPDATE EstGemsPagar SET Empresa = " + MSqlStr(TxtNovaEmpresa)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
            SQL = SQL + " AND Empresa = " + MSqlStr(TxtEmpresa)
            AbreTabela.SqlSELECT (SQL)
            SQL = "UPDATE EstGemsPagar SET Registro = " + MSqlStr(NovoRegistro) + " WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando EstGemsAplicacao ..."
            SQL = "UPDATE EstGemsAplicacao SET Registro = " + MSqlStr(NovoRegistro) + " WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando EstGemsDesc ..."
            SQL = "UPDATE EstGemsDesc SET Registro = " + MSqlStr(NovoRegistro) + " WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando EstEtiqueta ..."
            SQL = "UPDATE EstEtiqueta SET Gems = " + MSqlStr(NovoRegistro) + " WHERE Gems = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando EstMovimento ..."
            SQL = "UPDATE EstMovimento SET Gems = " + MSqlStr(NovoRegistro) + " WHERE Gems = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando EstResumo ..."
            SQL = "UPDATE EstResumo SET Gems = " + MSqlStr(NovoRegistro) + " WHERE Gems = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            Me.Caption = "Trocando CapProcesso ..."
            SQL = "UPDATE CapProcesso SET GemRegistro = " + MSqlStr(NovoRegistro) + " WHERE GemRegistro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Me.Caption = "Excluindo EstGems ..."
            SQL = "DELETE EstGems WHERE Registro = " + MSqlStr(TxtRegistro)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            Arquivo.CommitTrans
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
            Me.Caption = Titulo
        End If
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtTipoGems_GotFocus()
    TxtEmpresaEntrada.Enabled = False
    TxtEmpresaSaida.Enabled = False
    TxtTipoGems.SelStart = 0
    TxtTipoGems.SelLength = Len(TxtTipoGems)
    TxtTipoGems.BackColor = &H80000016
End Sub
Private Sub TxtTipoGems_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoGems_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AnalisaCampos
        TabNavegacao.Tab = 0
        If Fisco = False And TxtTipoGems = "8" Then
            MsgBox "Tipo de Gems Não Autorizada", vbExclamation, "Atenção  ! ! !"
            TxtTipoGems.SetFocus
        End If
        If TxtTipoGems = "1" Then
            TxtEmpresaEntrada.Enabled = True
            TxtLocal.SetFocus
            Exit Sub
        End If
        If TxtTipoGems = "2" Then
            TxtEmpresaEntrada.Enabled = True
            TxtEmpresaSaida.Enabled = True
            TxtEmpresaEntrada.SetFocus
            Exit Sub
        End If
        If TxtTipoGems = "3" Then
            TxtEmpresaEntrada.Enabled = True
            TxtUsuarioCadastro.SetFocus
            Exit Sub
        End If
        If TxtTipoGems = "4" Then
            TxtEmpresaSaida.Enabled = True
            TxtUsuarioCadastro.SetFocus
            Exit Sub
        End If
        If TxtTipoGems = "5" Then
            TxtEmpresaSaida.Enabled = True
            If EmpresaFixa <> "00" And (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
                TxtTipoMovimento = "888"
            Else
                TxtTipoMovimento = "777"
            End If
            DescricaoTipoMovimento
            TxtUsuarioCadastro.SetFocus
            Exit Sub
        End If
        If TxtTipoGems = "6" Then
            TxtEmpresaEntrada.Enabled = True
            TxtLocal.SetFocus: Exit Sub
        End If
        If TxtTipoGems = "7" Then
            TxtEmpresaSaida.Enabled = True
            TxtUsuarioCadastro.SetFocus
            Exit Sub
        End If
        If TxtTipoGems = "8" Then
            TxtEmpresaSaida.Enabled = True
            TxtTipoMovimento = "666": DescricaoTipoMovimento
            TxtUsuarioCadastro.SetFocus
            Exit Sub
        End If
        On Error Resume Next
        TxtUsuarioCadastro.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("1") Or KeyAscii > Asc("8") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoGems_LostFocus()
    TxtTipoGems.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoGems) <> 0 Then
        MascTip = "#": MascCpo = TxtTipoGems: Mascara: TxtTipoGems = MascRet
        LblNavegacaoDescricao
        AnalisaCampos
    End If
End Sub
Private Sub AnalisaCampos()
    LblPrazObs.Visible = False
    lblGems(3) = "&Empr.Entrada:"
    TxtDocumentoCnpjCpf.Enabled = True
    TxtDocumentoEmitente.Enabled = True
    '****************************************************************************************************************************
    '********************************************* CAMPOS BLOQUEADOS POR TIPO DE GEMS *******************************************
    '****************************************************************************************************************************
    TestaGnre
    '************************************************************************************************************************
    If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        If TxtTipoGems = "6" And (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then lblGems(3) = "&Empresa Devol:"
        TxtEmpresaEntrada = EmpresaBasica: TxtEmpresaEntrada.Visible = True: lblGems(3).Visible = True: LblEmpresaEntradaDescricao.Visible = True: DescricaoEmpresaEntrada
        TxtEmpresaSaida = "": TxtEmpresaSaida.Visible = False: lblGems(4).Visible = False: LblEmpresaSaidaDescricao.Visible = False
        TxtPedido.Visible = True: lblGems(6).Visible = True
        TxtEtiquetaOk.Visible = True: lblGems(10).Visible = True
        TxtPagarOk.Visible = True: lblGems(12).Visible = True
        TxtReceberOk.Visible = True: lblGems(13).Visible = True
        If PagarObrigatorio = True Then
            LblTipoMovimentoPg.Visible = True: TxtTipoMovimentoPg.Visible = True: LblTipoMovimentoPgDescricao.Visible = True
            TxtPrazo.Visible = True
            LblPrazo.Visible = True
            LblPrazObs.Visible = True
        End If
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        TxtDocumentoEmitente.Visible = True: LblDocumentoEmitente.Visible = True: LblDocumentoEmitenteDescricao.Visible = True
        TxtDocumentoCnpjCpf.Visible = True
        LblDocumento.Visible = True: TxtDocumento.Visible = True
        LblDocumentoSerie.Visible = True: TxtDocumentoSerie.Visible = True
        LblDocumentoEspecie.Visible = True: TxtDocumentoEspecie.Visible = True
        LblDocumentoData.Visible = True: TxtDocumentoData.Visible = True
        TxtCfop.Visible = True: LblCfop.Visible = True: LblCfopDescricao.Visible = True
        LblCf.Visible = True: TxtCf.Visible = True: LblCFDescricao.Visible = True
        TxtIpi.Visible = True: LblIpi.Visible = True
        TxtBaseIpi.Visible = True: LblBaseIpi.Visible = True
        TxtBaseIcms.Visible = True: LblBaseIcms.Visible = True
        TxtIcms.Visible = True: LblIcms.Visible = True
        TxtIcmsSt.Visible = True: LblIcmsSt.Visible = True
        TxtPautaFiscal.Visible = True: LblPautaFiscal.Visible = True
        TxtPautaFiscal.Visible = True: LblPautaFiscal.Visible = True
        TxtSegFrete.Visible = True: LblSegFrete.Visible = True
        TxtDespAces.Visible = True: LblDespAces.Visible = True
        TxtDesconto.Visible = True: LblDesconto.Visible = True
        TxtDescontoProduto.Visible = True: LblDescontoProduto.Visible = True
        TxtDescontoProduto.Visible = True: LblDescontoProduto.Visible = True
        CmdDesconto.Visible = True
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        TxtFreteItem.Visible = True: LblFreteItem.Visible = True
        TxtFreteNota.Visible = True: LblFreteNota.Visible = True
        TxtFreteAliquota.Visible = True: LblFreteAliquota.Visible = True
        TxtDespAcesItem.Visible = True: LblDespAcesItem.Visible = True
        TxtDespAcesAliquota.Visible = True: LblDespAcesAliquota.Visible = True
        TxtDescontoItem.Visible = True: LblDescontoItem.Visible = True
        CmdZerar.Visible = True
        '************************************************************************************************************************
        '***************************************** APLICACAO 4 ******************************************************************
        '************************************************************************************************************************
        FraAplicacaoPrincipal.Visible = True
        '************************************************************************************************************************
        '***************************************** PAGAR 5 **********************************************************************
        '************************************************************************************************************************
        FraPagarPrincipal.Visible = True
        '************************************************************************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        If EmpresaBasica <= "50" Then
            FraFiscaisPrincipal.Visible = True
        End If
        If TxtTipoGems = "6" Then
            FraPagarPrincipal.Enabled = False
        End If
        If TxtTipoGems = "1" Then
            If Pagar = True Then FraPagarPrincipal.Enabled = True
        End If
    End If
    If TxtTipoGems = "2" Then
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        If TxtEmpresaEntrada = "" Then TxtEmpresaEntrada = EmpresaBasica
        TxtEmpresaEntrada.Visible = True: lblGems(3).Visible = True: LblEmpresaEntradaDescricao.Visible = True: DescricaoEmpresaEntrada
        TxtDocumentoCnpjCpf.Visible = True: TxtDocumentoCnpjCpf.Enabled = False: TxtDocumentoEmitente.Enabled = False
        TxtEmpresaSaida.Visible = True: lblGems(4).Visible = True: LblEmpresaSaidaDescricao.Visible = True: DescricaoEmpresaSaida
        TxtPedido.Visible = False: lblGems(6).Visible = False
        TxtPrazo.Visible = False: LblPrazo.Visible = False
        TxtEtiquetaOk.Visible = True: lblGems(10).Visible = True
        TxtPagarOk.Visible = False: lblGems(12).Visible = False
        TxtReceberOk.Visible = False: lblGems(13).Visible = False
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        TxtDocumentoEmitente.Visible = True: LblDocumentoEmitente.Visible = True: LblDocumentoEmitenteDescricao.Visible = True
        TxtDocumentoCnpjCpf.Visible = True
        LblTipoMovimentoPg.Visible = False: TxtTipoMovimentoPg.Visible = False: LblTipoMovimentoPgDescricao.Visible = False
        TxtPrazo.Visible = False
        LblPrazo.Visible = False
        LblPrazObs.Visible = False
        LblCf.Visible = False: TxtCf.Visible = False: LblCFDescricao.Visible = False
        LblDocumento.Visible = True: TxtDocumento.Visible = True
        LblDocumentoSerie.Visible = True: TxtDocumentoSerie.Visible = True
        LblDocumentoEspecie.Visible = True: TxtDocumentoEspecie.Visible = True
        LblDocumentoData.Visible = True: TxtDocumentoData.Visible = True
        TxtCfop.Visible = True: LblCfop.Visible = True: LblCfopDescricao.Visible = True
        TxtIpi.Visible = True: LblIpi.Visible = True
        TxtBaseIpi.Visible = True: LblBaseIpi.Visible = True
        TxtBaseIcms.Visible = True: LblBaseIcms.Visible = True
        TxtIcms.Visible = True: LblIcms.Visible = True
        TxtIcmsSt.Visible = True: LblIcmsSt.Visible = True
        TxtPautaFiscal.Visible = True: LblPautaFiscal.Visible = True
        TxtSegFrete = "": TxtSegFrete.Visible = False: LblSegFrete.Visible = False
        TxtDespAces = "": TxtDespAces.Visible = False: LblDespAces.Visible = False
        TxtDesconto = "": TxtDesconto.Visible = False: LblDesconto.Visible = False
        TxtDescontoProduto = "": TxtDescontoProduto.Visible = False: LblDescontoProduto.Visible = False
        TxtDespDiversas = "": TxtDespDiversas.Visible = False: LblDespDiversas.Visible = False
        TxtDespDiversasTr = "": TxtDespDiversasTr.Visible = False: LblDespDiversasTr.Visible = False
        CmdDesconto.Visible = False
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        TxtFreteItem = "": TxtFreteItem.Visible = False: LblFreteItem.Visible = False
        TxtFreteNota = "": TxtFreteNota.Visible = False: LblFreteNota.Visible = False
        TxtFreteAliquota = "": TxtFreteAliquota.Visible = False: LblFreteAliquota.Visible = False
        TxtDespAcesItem = "": TxtDespAcesItem.Visible = False: LblDespAcesItem.Visible = False
        TxtDespAcesAliquota = "": TxtDespAcesAliquota.Visible = False: LblDespAcesAliquota.Visible = False
        TxtDescontoItem = "": TxtDescontoItem.Visible = False: LblDescontoItem.Visible = False
        CmdZerar.Visible = False
        '************************************************************************************************************************
        '***************************************** APLICACAO 4 ******************************************************************
        '************************************************************************************************************************
        FraAplicacaoPrincipal.Visible = False
        '************************************************************************************************************************
        '***************************************** PAGAR 5 **********************************************************************
        '************************************************************************************************************************
        FraPagarPrincipal.Visible = False
        '************************************************************************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        If EmpresaBasica <= "50" Then
            FraFiscaisPrincipal.Visible = True
        End If
    End If
    If TxtTipoGems = "3" Then
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        If TxtEmpresaEntrada = "" Then TxtEmpresaEntrada = EmpresaBasica
        TxtEmpresaEntrada.Visible = True: lblGems(3).Visible = True: LblEmpresaEntradaDescricao.Visible = True: DescricaoEmpresaEntrada
        TxtEmpresaSaida = "": TxtEmpresaSaida.Visible = False: lblGems(4).Visible = False: LblEmpresaSaidaDescricao.Visible = False
        TxtPedido.Visible = False: lblGems(6).Visible = False
        TxtPrazo.Visible = False: LblPrazo.Visible = False
        TxtEtiquetaOk.Visible = False: lblGems(10).Visible = False
        TxtPagarOk.Visible = False: lblGems(12).Visible = False
        TxtReceberOk.Visible = False: lblGems(13).Visible = False
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        TxtDocumentoEmitente = "": TxtDocumentoEmitente.Visible = False: LblDocumentoEmitente.Visible = False: LblDocumentoEmitenteDescricao.Visible = False
        TxtDocumentoCnpjCpf.Visible = False: TxtDocumentoCnpjCpf.Visible = False
        LblTipoMovimentoPg.Visible = False
        TxtTipoMovimentoPg.Visible = False
        LblTipoMovimentoPgDescricao.Visible = False
        TxtPrazo.Visible = False
        LblPrazo.Visible = False
        LblPrazObs.Visible = False
        LblCf.Visible = False
        TxtCf.Visible = False
        LblCFDescricao.Visible = False
        LblDocumento.Visible = True: TxtDocumento.Visible = True
        LblDocumentoSerie.Visible = False: TxtDocumentoSerie.Visible = False
        LblDocumentoEspecie.Visible = True: TxtDocumentoEspecie.Visible = True
        LblDocumentoData.Visible = False: TxtDocumentoData.Visible = False
        TxtCfop = "0000": TxtCfop.Visible = False: LblCfop.Visible = False: LblCfopDescricao.Visible = False
        TxtIpi.Visible = False: LblIpi.Visible = False
        TxtBaseIpi.Visible = False: LblBaseIpi.Visible = False
        TxtBaseIcms.Visible = False: LblBaseIcms.Visible = False
        TxtIcms.Visible = False: LblIcms.Visible = False
        TxtIcmsSt.Visible = False: LblIcmsSt.Visible = False
        TxtPautaFiscal.Visible = False: LblPautaFiscal.Visible = False
        TxtSegFrete = "": TxtSegFrete.Visible = False: LblSegFrete.Visible = False
        TxtDespAces = "": TxtDespAces.Visible = False: LblDespAces.Visible = False
        TxtDesconto = "": TxtDesconto.Visible = False: LblDesconto.Visible = False
        TxtDescontoProduto = "": TxtDescontoProduto.Visible = False: LblDescontoProduto.Visible = False
        TxtDespDiversas = "": TxtDespDiversas.Visible = False: LblDespDiversas.Visible = False
        TxtDespDiversasTr = "": TxtDespDiversasTr.Visible = False: LblDespDiversasTr.Visible = False
        CmdDesconto.Visible = False
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        TxtFreteItem = "": TxtFreteItem.Visible = False: LblFreteItem.Visible = False
        TxtFreteNota = "": TxtFreteNota.Visible = False: LblFreteNota.Visible = False
        TxtFreteAliquota = "": TxtFreteAliquota.Visible = False: LblFreteAliquota.Visible = False
        TxtDespAcesItem = "": TxtDespAcesItem.Visible = False: LblDespAcesItem.Visible = False
        TxtDespAcesAliquota = "": TxtDespAcesAliquota.Visible = False: LblDespAcesAliquota.Visible = False
        TxtDescontoItem = "": TxtDescontoItem.Visible = False: LblDescontoItem.Visible = False
        CmdZerar.Visible = False
        '************************************************************************************************************************
        '***************************************** APLICACAO 4 ******************************************************************
        '************************************************************************************************************************
        FraAplicacaoPrincipal.Visible = True
        '************************************************************************************************************************
        '***************************************** PAGAR 5 **********************************************************************
        '************************************************************************************************************************
        FraPagarPrincipal.Visible = False
        '************************************************************************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        If EmpresaBasica <= "50" Then
            FraFiscaisPrincipal.Visible = True
        End If
    End If
    If TxtTipoGems = "4" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        If TxtEmpresaSaida = "" Then TxtEmpresaSaida = EmpresaBasica
        TxtEmpresaEntrada = "": TxtEmpresaEntrada.Visible = False: lblGems(3).Visible = False: LblEmpresaEntradaDescricao.Visible = False
        TxtEmpresaSaida.Visible = True: lblGems(4).Visible = True: LblEmpresaSaidaDescricao.Visible = True: DescricaoEmpresaSaida
        TxtPedido.Visible = False: lblGems(6).Visible = False
        TxtPrazo.Visible = False: LblPrazo.Visible = False
        TxtEtiquetaOk.Visible = False: lblGems(10).Visible = False
        TxtPagarOk.Visible = False: lblGems(12).Visible = False
        TxtReceberOk.Visible = False: lblGems(13).Visible = False
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        TxtDocumentoEmitente = "": TxtDocumentoEmitente.Visible = False: LblDocumentoEmitente.Visible = False: LblDocumentoEmitenteDescricao.Visible = False
        LblTipoMovimentoPg.Visible = False
        TxtTipoMovimentoPg.Visible = False
        LblTipoMovimentoPgDescricao.Visible = False
        TxtPrazo.Visible = False
        LblPrazo.Visible = False
        LblPrazObs.Visible = False
        LblCf.Visible = False
        TxtCf.Visible = False
        LblCFDescricao.Visible = False
        TxtDocumentoCnpjCpf = "": TxtDocumentoCnpjCpf.Visible = False
        LblDocumento.Visible = True: TxtDocumento.Visible = True
        LblDocumentoSerie.Visible = False: TxtDocumentoSerie.Visible = False
        LblDocumentoEspecie.Visible = True: TxtDocumentoEspecie.Visible = True
        LblDocumentoData.Visible = False: TxtDocumentoData.Visible = False
        TxtCfop = "0000": TxtCfop.Visible = False: LblCfop.Visible = False: LblCfopDescricao.Visible = False
        TxtIpi.Visible = False: LblIpi.Visible = False
        TxtBaseIpi.Visible = False: LblBaseIpi.Visible = False
        TxtBaseIcms.Visible = False: LblBaseIcms.Visible = False
        TxtIcms.Visible = False: LblIcms.Visible = False
        TxtIcmsSt.Visible = False: LblIcmsSt.Visible = False
        TxtPautaFiscal.Visible = False: LblPautaFiscal.Visible = False
        TxtSegFrete = "": TxtSegFrete.Visible = False: LblSegFrete.Visible = False
        TxtDespAces = "": TxtDespAces.Visible = False: LblDespAces.Visible = False
        TxtDesconto = "": TxtDesconto.Visible = False: LblDesconto.Visible = False
        TxtDescontoProduto = "": TxtDescontoProduto.Visible = False: LblDescontoProduto.Visible = False
        TxtDespDiversas = "": TxtDespDiversas.Visible = False: LblDespDiversas.Visible = False
        TxtDespDiversasTr = "": TxtDespDiversasTr.Visible = False: LblDespDiversasTr.Visible = False
        CmdDesconto.Visible = False
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        TxtFreteItem = "": TxtFreteItem.Visible = False: LblFreteItem.Visible = False
        TxtFreteNota = "": TxtFreteNota.Visible = False: LblFreteNota.Visible = False
        TxtFreteAliquota = "": TxtFreteAliquota.Visible = False: LblFreteAliquota.Visible = False
        TxtDespAcesItem = "": TxtDespAcesItem.Visible = False: LblDespAcesItem.Visible = False
        TxtDespAcesAliquota = "": TxtDespAcesAliquota.Visible = False: LblDespAcesAliquota.Visible = False
        TxtDescontoItem = "": TxtDescontoItem.Visible = False: LblDescontoItem.Visible = False
        CmdZerar.Visible = False
        '************************************************************************************************************************
        '***************************************** APLICACAO 4 ******************************************************************
        '************************************************************************************************************************
        If TxtTipoGems = "4" Then FraAplicacaoPrincipal.Visible = True
        '************************************************************************************************************************
        '***************************************** PAGAR 5 **********************************************************************
        '************************************************************************************************************************
        FraPagarPrincipal.Visible = False
        '************************************************************************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        FraFiscaisPrincipal.Visible = False
    End If
    If TxtTipoGems = "5" Then
        '************************************************************************************************************************
        '***************************************** CADASTRO 1 *******************************************************************
        '************************************************************************************************************************
        If TxtEmpresaEntrada = "" Then TxtEmpresaEntrada = EmpresaBasica
        TxtEmpresaEntrada.Visible = True: lblGems(3).Visible = True: LblEmpresaEntradaDescricao.Visible = True: DescricaoEmpresaEntrada
        TxtEmpresaSaida = "": TxtEmpresaSaida.Visible = False: lblGems(4).Visible = False: LblEmpresaSaidaDescricao.Visible = False
        TxtPedido.Visible = False: lblGems(6).Visible = False
        TxtPrazo.Visible = False: LblPrazo.Visible = False
        TxtEtiquetaOk.Visible = True: lblGems(10).Visible = True
        TxtPagarOk.Visible = False: lblGems(12).Visible = False
        TxtReceberOk.Visible = False: lblGems(13).Visible = False
        '************************************************************************************************************************
        '***************************************** CONTABIL 2 *******************************************************************
        '************************************************************************************************************************
        TxtDocumentoEmitente = "": TxtDocumentoEmitente.Visible = False: LblDocumentoEmitente.Visible = False: LblDocumentoEmitenteDescricao.Visible = False
        TxtDocumentoCnpjCpf = "": TxtDocumentoCnpjCpf.Visible = False
        LblTipoMovimentoPg.Visible = False
        TxtTipoMovimentoPg.Visible = False
        LblTipoMovimentoPgDescricao.Visible = False
        TxtPrazo.Visible = False
        LblPrazo.Visible = False
        LblPrazObs.Visible = False
        LblCf.Visible = False
        TxtCf.Visible = False
        LblCFDescricao.Visible = False
        LblDocumento.Visible = True: TxtDocumento.Visible = True
        LblDocumentoSerie.Visible = False: TxtDocumentoSerie.Visible = False
        LblDocumentoEspecie.Visible = True: TxtDocumentoEspecie.Visible = True
        LblDocumentoData.Visible = False: TxtDocumentoData.Visible = False
        TxtCfop = "0000": TxtCfop.Visible = False: LblCfop.Visible = False: LblCfopDescricao.Visible = False
        TxtIpi.Visible = False: LblIpi.Visible = False
        TxtBaseIpi.Visible = False: LblBaseIpi.Visible = False
        TxtBaseIcms.Visible = False: LblBaseIcms.Visible = False
        TxtIcms.Visible = False: LblIcms.Visible = False
        TxtIcmsSt.Visible = False: LblIcmsSt.Visible = False
        TxtPautaFiscal.Visible = False: LblPautaFiscal.Visible = False
        TxtSegFrete = "": TxtSegFrete.Visible = False: LblSegFrete.Visible = False
        TxtDespAces = "": TxtDespAces.Visible = False: LblDespAces.Visible = False
        TxtDesconto = "": TxtDesconto.Visible = False: LblDesconto.Visible = False
        TxtDescontoProduto = "": TxtDescontoProduto.Visible = False: LblDescontoProduto.Visible = False
        TxtDespDiversas = "": TxtDespDiversas.Visible = False: LblDespDiversas.Visible = False
        TxtDespDiversasTr = "": TxtDespDiversasTr.Visible = False: LblDespDiversasTr.Visible = False
        CmdDesconto.Visible = False
        '************************************************************************************************************************
        '***************************************** PRODUTO 3 ********************************************************************
        '************************************************************************************************************************
        TxtFreteItem = "": TxtFreteItem.Visible = False: LblFreteItem.Visible = False
        TxtFreteNota = "": TxtFreteNota.Visible = False: LblFreteNota.Visible = False
        TxtFreteAliquota = "": TxtFreteAliquota.Visible = False: LblFreteAliquota.Visible = False
        TxtDespAcesItem = "": TxtDespAcesItem.Visible = False: LblDespAcesItem.Visible = False
        TxtDespAcesAliquota = "": TxtDespAcesAliquota.Visible = False: LblDespAcesAliquota.Visible = False
        TxtDescontoItem = "": TxtDescontoItem.Visible = False: LblDescontoItem.Visible = False
        CmdZerar.Visible = False
        '************************************************************************************************************************
        '***************************************** APLICACAO 4 ******************************************************************
        '************************************************************************************************************************
        FraAplicacaoPrincipal.Visible = False
        '************************************************************************************************************************
        '***************************************** PAGAR 5 **********************************************************************
        '************************************************************************************************************************
        FraPagarPrincipal.Visible = False
        '************************************************************************************************************************
        '***************************************** FISCAIS 6 ********************************************************************
        '************************************************************************************************************************
        If EmpresaBasica <= "50" Then
            FraFiscaisPrincipal.Visible = True
        End If
    End If
    '****************************************************************************************************************************
End Sub
Private Sub TxtEmpresaEntrada_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpresaEntrada.SelStart = 0
    TxtEmpresaEntrada.SelLength = Len(TxtEmpresaEntrada)
    TxtEmpresaEntrada.BackColor = &H80000016
End Sub
Private Sub TxtEmpresaEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresaEntrada = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresaEntrada
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpresaEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresaEntrada_LostFocus()
    TxtEmpresaEntrada.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresaEntrada) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresaEntrada: Mascara: TxtEmpresaEntrada = MascRet
        DescricaoEmpresaEntrada
    End If
End Sub
Private Sub DescricaoEmpresaEntrada()
    If TxtEmpresaEntrada = "" Then Exit Sub
    If CalcularConferir = True Then Exit Sub
    If TxtTipoGems = "1" Or TxtTipoGems = "3" Or TxtTipoGems = "5" Or TxtTipoGems = "6" Then TxtEmpresaEntrada = TxtEmpresa
    If Flag51 = True Then
        If EmpresaBasica > "50" And TxtEmpresaEntrada < "50" Then
            MsgBox "Empresa Entrada Invalida", vbExclamation, "Atenção  ! ! !"
            If TxtEmpresaEntrada.Enabled = True Then TxtEmpresaEntrada.SetFocus
            Exit Sub
        End If
    Else
        If EmpresaBasica > "50" And TxtEmpresaEntrada <= "50" Then
            MsgBox "Empresa Entrada Invalida", vbExclamation, "Atenção  ! ! !"
            If TxtEmpresaEntrada.Enabled = True Then TxtEmpresaEntrada.SetFocus
            Exit Sub
        End If
    End If
    On Error Resume Next
    If TxtTipoGems = "1" Or TxtTipoGems = "3" Or TxtTipoGems = "5" Or TxtTipoGems = "6" Then TxtEmpresaEntrada = TxtEmpresa
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresaEntrada + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaEntradaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaEntradaDescricao.Caption = ""
        If TxtEmpresaEntrada <> "" Then
            MsgBox "Empresa Entrada Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            If TxtEmpresaEntrada.Enabled = True Then TxtEmpresaEntrada.SetFocus
            Exit Sub
        End If
    End If
    Set TblCons = Nothing
    If TxtTipoGems = "1" Or TxtTipoGems = "3" Or TxtTipoGems = "5" Or TxtTipoGems = "6" Then
        If TxtEmpresaEntrada <> TxtEmpresa Then
            MsgBox "Obrigatório ser a Empresa " + TxtEmpresa, vbCritical, "Atenção  ! ! !"
            TxtEmpresaEntrada = TxtEmpresa
            If TxtEmpresaEntrada.Enabled = True Then TxtEmpresaEntrada.SetFocus
            Exit Sub
        End If
    End If
    If TxtTipoGems = "2" And TxtEmpresaSaida = TxtEmpresaEntrada And TxtEmpresaSaida <> "" And TxtEmpresaEntrada <> "" Then
        If TxtEmpresaSaida <> TxtEmpresa Then
            MsgBox "Obrigatório ser a Empresas Diferente", vbCritical, "Atenção  ! ! !"
            If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
            Exit Sub
        End If
        If MVal(TxtEmpresaSaida) > 50 And MVal(TxtEmpresa) <= 50 Then
            MsgBox "Obrigatório Empresa de Saida ser menor que 50", vbCritical, "Atenção  ! ! !"
            If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
            Exit Sub
        End If
        If MVal(TxtEmpresaSaida) <= 50 And MVal(TxtEmpresa) > 50 Then
            MsgBox "Obrigatório Empresa de Saida ser maior que 50", vbCritical, "Atenção  ! ! !"
            If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
            Exit Sub
        End If
    End If
    If TxtTipoGems = "2" Then
        If TxtEmpresaSaida <> "" And TxtEmpresaEntrada <> "" Then
            If Not (TxtEmpresaSaida = EmpresaBasica Or TxtEmpresaEntrada = EmpresaBasica) Then
                MsgBox "Obrigatório uma das Empresas ser " + EmpresaBasica, vbCritical, "Atenção  ! ! !"
                If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
                Exit Sub
            End If
        End If
    End If
End Sub
Private Sub TxtEmpresaSaida_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpresaSaida.SelStart = 0
    TxtEmpresaSaida.SelLength = Len(TxtEmpresaSaida)
    TxtEmpresaSaida.BackColor = &H80000016
End Sub
Private Sub TxtEmpresaSaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresaSaida = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresaSaida
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpresaSaida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresaSaida_LostFocus()
    TxtEmpresaSaida.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresaSaida) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresaSaida: Mascara: TxtEmpresaSaida = MascRet
        DescricaoEmpresaSaida
    End If
End Sub
Private Sub DescricaoEmpresaSaida()
    If TxtEmpresaSaida = "" Then Exit Sub
    If CalcularConferir = True Then Exit Sub
    If EmpresaBasica > "50" And TxtEmpresaSaida <= "50" Then
        MsgBox "Saida Entrada Invalida", vbExclamation, "Atenção  ! ! !"
        If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
        Exit Sub
    End If
    If TxtTipoGems = "3" Then TxtEmpresaSaida = TxtEmpresa
    If TxtEmpresaSaida <> "" Then
        SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresaSaida + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblEmpresaSaidaDescricao.Caption = TblCons("Nome")
            NomeEmp = TblCons("Nome")
        Else
            LblEmpresaSaidaDescricao.Caption = ""
            If TxtEmpresaSaida <> "" Then
                MsgBox "EmpresaSaida Não Cadastrado", vbExclamation, "Atenção  ! ! !"
                If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
                Exit Sub
            End If
        End If
        Set TblCons = Nothing
    End If
    If TxtTipoGems = "2" And TxtEmpresaSaida = TxtEmpresaEntrada And TxtEmpresaSaida <> "" And TxtEmpresaEntrada <> "" Then
        MsgBox "Obrigatório ser a Empresas Diferente", vbCritical, "Atenção  ! ! !"
        TxtEmpresaSaida = ""
        LblEmpresaSaidaDescricao.Caption = ""
        If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
        Exit Sub
    End If
    If TxtTipoGems = "4" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        If TxtEmpresaSaida <> TxtEmpresa Then
            MsgBox "Obrigatório ser a Empresa " + TxtEmpresa, vbCritical, "Atenção  ! ! !"
            TxtEmpresaSaida = TxtEmpresa
            TxtEmpresaSaida = TxtEmpresa
            If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
            Exit Sub
        End If
    End If
    If TxtTipoGems = "2" Then
        If TxtEmpresaEntrada = "" Then TxtEmpresaEntrada = EmpresaBasica
        If TxtEmpresaSaida <> "" And TxtEmpresaEntrada <> "" Then
            If Not (TxtEmpresaSaida = EmpresaBasica Or TxtEmpresaEntrada = EmpresaBasica) Then
                MsgBox "Obrigatório uma das Empresas ser " + EmpresaBasica, vbCritical, "Atenção  ! ! !"
                TxtEmpresaEntrada = EmpresaBasica
                DescricaoEmpresaEntrada
                If TxtEmpresaSaida.Enabled = True Then TxtEmpresaSaida.SetFocus
                Exit Sub
            End If
        End If
        '************************************************************************************************************************
        If TxtEmpresaSaida <> "" Then
            If EmpresaAlmox <> TxtEmpresaSaida Then
                '****************************************************************************************************************
                SQL = "SELECT Nome,Cnpj FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresaSaida + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                NomeEmp = TblCons("Nome")
                CnpjEmp = TblCons("Cnpj")
                Set TblCons = Nothing
                '****************************************************************************************************************
                SQL = "SELECT Codigo FROM CadFornecedor  WHERE CnpjCpf = " + MSqlStr(CnpjEmp) + " ORDER BY Tipo,Codigo"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                TxtDocumentoCnpjCpf = CnpjEmp
                TxtDocumentoEmitente = TblCons("Codigo")
                Set TblCons = Nothing
                '****************************************************************************************************************
            Else
                '****************************************************************************************************************
                SQL = "SELECT Nome,Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr("01")
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                NomeEmp = TblCons("Nome")
                CnpjEmp = TblCons("Cnpj")
                Set TblCons = Nothing
                '****************************************************************************************************************
                SQL = "SELECT Codigo FROM CadFornecedor  WHERE CnpjCpf = " + MSqlStr(CnpjEmp) + " ORDER BY Tipo,Codigo"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                TxtDocumentoCnpjCpf = CnpjEmp
                TxtDocumentoEmitente = TblCons("Codigo")
                Set TblCons = Nothing
                '****************************************************************************************************************
            End If
        End If
        DescricaoDocumentoEmitente
    End If
    If TxtTipoGems = "4" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        '************************************************************************************************************************
        SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaBasica)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        CnpjEmp = TblCons("Cnpj")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM CadFornecedor  WHERE CnpjCpf = " + MSqlStr(CnpjEmp) + " ORDER BY Tipo,Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Me.Hide
            MsgBox "FAVOR CADASTRAR O FORNCEDEDOR" + Chr(13) + Chr(13) + NomeEmp + Chr(13) + "CNPJCPF = " + CnpjEmp, vbExclamation, "Atenção  ! ! !"
            Me.Show: DoEvents
            Ativa_Botao
            Exit Sub
        End If
        TxtDocumentoCnpjCpf = CnpjEmp
        TxtDocumentoEmitente = TblCons("Codigo")
        Set TblCons = Nothing
        '************************************************************************************************************************
    End If
End Sub
Private Sub TxtLocal_GotFocus()
    If TxtRegistro <> "" And TxtLocal = "" Then TxtLocal = "000" + EmpresaBasica: DescricaoLocal
    MensStatusBar "[F1]-Grid"
    TxtLocal.SelStart = 0
    TxtLocal.SelLength = Len(TxtLocal)
    TxtLocal.BackColor = &H80000016
End Sub
Private Sub TxtLocal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtLocal = ""
        FocoPoint = True
        Set Foco = Me.TxtLocal
        FrmGridEstLocal.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLocal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLocal_LostFocus()
    TxtLocal.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtLocal) <> 0 Then
        MascTip = "#####": MascCpo = TxtLocal: Mascara: TxtLocal = MascRet
        DescricaoLocal
    End If
End Sub
Private Sub DescricaoLocal()
    If TxtRegistro <> "" And TxtLocal = "" Then TxtLocal = "000" + EmpresaBasica
    On Error Resume Next
    SQL = "SELECT * FROM EstLocal WHERE Codigo = " + AspTip + TxtLocal + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblLocalDescricao.Caption = TblCons("Nome")
    Else
        LblLocalDescricao.Caption = ""
        MsgBox "Local Não Cadastrado", vbExclamation, "Atenção  ! ! !"
        TxtLocal.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPedido_GotFocus()
    TxtPedido.SelStart = 0
    TxtPedido.SelLength = Len(TxtPedido)
    TxtPedido.BackColor = &H80000016
End Sub
Private Sub TxtPedido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPedido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPedido_LostFocus()
    TxtPedido.BackColor = &H80000005
    '****************************************************************************************************************************
    If Fisco = True Then Exit Sub
    '****************************************************************************************************************************
    If BloqCompra = True And Trim(TxtPedido) = "" Then
        Me.Hide
        MsgBox "     OBRIGATORIO INFORMAR" + Chr(13) + Chr(13) + "   NUMERAÇÃO DOS PEDIDOS ." + Chr(13) + Chr(13) + "EX:123/5475-Separado por Barras", vbExclamation, "Atenção  ! ! !"
        Me.Show: DoEvents
        TxtPedido.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    If Len(TxtPedido) <> 0 Then
        Cpo = ""
        CpoOk = ""
        Ms = ""
        For A = 1 To Len(TxtPedido)
            If Mid(TxtPedido, A, 1) <> "/" Then
                Cpo = Cpo + Mid(TxtPedido, A, 1)
            Else
                MascTip = "##########": MascCpo = Cpo: Mascara: CpoOk = CpoOk + MascRet + "/"
                GoSub TestaPedido
                Cpo = ""
            End If
        Next A
        MascTip = "##########": MascCpo = Cpo: Mascara: CpoOk = CpoOk + MascRet
        GoSub TestaPedido
        TxtPedido = CpoOk
        If Ms <> "" Then
            MsgBox "Não Cadastrado" + Chr(13) + Chr(13) + Ms, vbExclamation, "Atenção  ! ! !"
        End If
    End If
    Exit Sub
TestaPedido:
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        If TxtEmpresa <> "48" Then
            SQL = "SELECT Registro FROM SicPed WHERE Registro = " + MSqlStr(MascRet)
        Else
            SQL = "SELECT Registro FROM CrossDockCadPed WHERE Registro = " + MSqlStr(MascRet)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            Ms = Ms + MascRet + Chr(13)
        End If
        Set TblCons = Nothing
    End If
    Return
End Sub
Private Sub TxtDocumentoEspecie_GotFocus()
    MensStatusBar "[F1]-Grid"
    If Opcao = "I" Or Opcao = "A" Or Opcao = "M" Then
        If TxtEmpresa <= "50" And TxtDocumentoEspecie = "" And (TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6") Then TxtDocumentoEspecie = "NF"
        If TxtDocumentoEspecie = "" And Not (TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6") Then TxtDocumentoEspecie = "RQ"
        If TxtDocumentoEspecie = "" And TxtEmpresa >= "51" Then TxtDocumentoEspecie = "RQ"
    End If
    TxtDocumentoEspecie.SelStart = 0
    TxtDocumentoEspecie.SelLength = Len(TxtDocumentoEspecie)
    TxtDocumentoEspecie.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDocumentoEspecie = ""
        FocoPoint = True
        Set Foco = Me.TxtDocumentoEspecie
        FrmGridCobDocTipo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "I" Or Opcao = "A" Then
            If TxtDocumento = Right(TxtRegistro, 6) Then
               MsgBox "VERIFIQUE SE O NÚMERO DO DOCUMENTOS ESTÁ CORRETO" + Chr(13) + Chr(13) + "             DOCUMENTO : " + TxtDocumento + "     ESPÉCIE : " + TxtDocumentoEspecie, vbApplicationModal, "Atenção  ! ! !"
            End If
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoEspecie_LostFocus()
    MensStatusBar ""
    TxtDocumentoEspecie.BackColor = &H80000005
    If Len(TxtDocumentoEspecie) <> 0 Then
        DescricaoDocumentoEspecie
    End If
End Sub
Private Sub DescricaoDocumentoEspecie()
    If TxtDocumentoEspecie = "" Then Exit Sub
    SQL = "SELECT * FROM CobDocTipo WHERE Codigo = " + AspTip + TxtDocumentoEspecie + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Especie Não Cadastrada", vbExclamation, "Atenção  ! ! !"
        TxtDocumentoEspecie.SetFocus
    Else
        If TblCons("Fiscal") = "X" Then
            ObsFiscal(2) = ""
            EspecieMovimentoEntrada = True
        Else
            ObsFiscal(2) = "ESPÉCIE NÃO AUTORIZA LCTO"
            EspecieMovimentoEntrada = False
            TxtCfop = "0000"
            DescricaoCfop
        End If
        If TxtEmpresa <= "50" Then
            If TxtDocumentoEspecie = "CT" Then
                TxtFreteNota = "X": TxtFreteAliquota = "12"
                TxtCfop = Left(TxtCfop, 1) + "353"
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDocumento_GotFocus()
    If (TxtTipoGems = "1" And TxtCfop = "0000") Or TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
      If TxtDocumento = "" Then
        TxtDocumento = Right(TxtRegistro, 6)
      End If
    End If
    TxtDocumento.SelStart = 0
    TxtDocumento.SelLength = Len(TxtDocumento)
    TxtDocumento.BackColor = &H80000016
End Sub
Private Sub TxtDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumento_LostFocus()
    TxtDocumento.BackColor = &H80000005
    If Len(TxtDocumento) <> 0 Then
        MascTip = "999######": MascCpo = TxtDocumento: Mascara: TxtDocumento = MascRet
        If (TxtTipoGems = "1" Or TxtTipoGems = "6") And MVal(TxtDocumento) = 0 Then TxtDocumento.SetFocus: Exit Sub
        TestaDocumento
    End If
End Sub
Private Sub TestaDocumento()
    If TxtRegistro <> "" And TxtDocumentoEmitente <> "" And TxtDocumento <> "" Then
        If MVal(TxtDocumento) <> 0 And MVal(TxtDocumento) <> Val(CStr(Format(TblWorkEmp("Data"), "DDMMYY"))) Then
            SQL = "SELECT Registro FROM EstGems"
            SQL = SQL + " WHERE"
            SQL = SQL + " Registro <> " + MSqlStr(TxtRegistro)
            SQL = SQL + " AND"
            SQL = SQL + " DocumentoEmitente = " + AspTip + TxtDocumentoEmitente + AspTip
            SQL = SQL + " AND"
            SQL = SQL + " Documento = " + AspTip + TxtDocumento + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MsgBox "Documento já cadastrado para esse emitente" + Chr(13) + Chr(13) + "    na GEMS número " + TblCons("Registro"), vbExclamation, "Atenção  ! ! !"
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub TxtDocumentoSerie_GotFocus()
    If Opcao = "I" And (TxtDocumentoSerie = "") Then
        TxtDocumentoSerie = "1"
    End If
    TxtDocumentoSerie.SelStart = 0
    TxtDocumentoSerie.SelLength = Len(TxtDocumentoSerie)
    TxtDocumentoSerie.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoSerie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoSerie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoSerie_LostFocus()
    TxtDocumentoSerie.BackColor = &H80000005
    If TxtDocumentoSerie = "CT" Then TxtDocumentoSerie = ""
    If (TxtDocumentoSerie = "0" Or TxtDocumentoSerie = "00" Or TxtDocumentoSerie = "000") Then
        MsgBox "Atenção! - Não e permitido valor {zero} no campo Série...", vbInformation, "Aviso..."
        TxtDocumentoSerie.Text = ""
        TxtDocumentoSerie.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtDocumentoData_GotFocus()
    If Opcao = "I" And (TxtDocumentoData = "" Or MVal(TxtDocumentoData) = 0) Then
        TxtDocumentoData = CStr(TblWorkEmp("Data"))
    End If
    TxtDocumentoData.SelStart = 0
    TxtDocumentoData.SelLength = Len(TxtDocumentoData)
    TxtDocumentoData.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoData_LostFocus()
    TxtDocumentoData.BackColor = &H80000005
    On Error Resume Next
    If TxtData = "" Then
        TabNavegacao.Tab = 0
        TxtData.SetFocus
        TxtData.SelStart = 0
        TxtData.SelLength = Len(TxtDocumentoData)
        TxtData.BackColor = &H80000016
        Exit Sub
    End If
    If Len(TxtDocumentoData) <> 0 Then
        Set Foco = Me.TxtDocumentoData
        MascTip = "##/##/####": MascCpo = TxtDocumentoData: Mascara: TxtDocumentoData = MascRet
        If CDate(TxtDocumentoData) > CDate(TxtData) Then
            MsgBox "Data documento superior a data da GEMS", vbCritical, "Atenção  ! ! !"
            TxtData = ""
            TabNavegacao.Tab = 0
            TxtData.SetFocus
            TxtData.SelStart = 0
            TxtData.SelLength = Len(TxtDocumentoData)
            TxtData.BackColor = &H80000016
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtDocumentoCnpjCpf_Change()
    If TxtDocumentoCnpjCpf = "" And TxtDocumentoEmitente = "" Then LblDocumentoEmitenteDescricao = ""
End Sub
Private Sub TxtDocumentoCnpjCpf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDocumentoCnpjCpf.SelStart = 0
    TxtDocumentoCnpjCpf.SelLength = Len(TxtDocumentoCnpjCpf)
    TxtDocumentoCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDocumentoCnpjCpf = ""
        FocoPoint = True
        Set Foco = Me.TxtDocumentoEmitente
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(",") Then KeyAscii = Asc("."): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao = "I" Or Opcao = "A" Then
            If Len(TxtDocumentoCnpjCpf) > 0 Then
                CnpjCpo = ""
                For A = 1 To Len(TxtDocumentoCnpjCpf)
                    If Mid(TxtDocumentoCnpjCpf, A, 1) >= "0" And Mid(TxtDocumentoCnpjCpf, A, 1) <= "9" Then
                        CnpjCpo = CnpjCpo + Mid(TxtDocumentoCnpjCpf, A, 1)
                    End If
                Next A
                CnpjCpo = Right("0000000000000000" + CnpjCpo, 14)
                Cnpj = Mid(CnpjCpo, 1, 2) + "." + Mid(CnpjCpo, 3, 3) + "." + Mid(CnpjCpo, 6, 3) + "/" + Mid(CnpjCpo, 9, 4) + "-" + Mid(CnpjCpo, 13, 2)
                Cpf = Mid(CnpjCpo, 4, 3) + "." + Mid(CnpjCpo, 7, 3) + "." + Mid(CnpjCpo, 10, 3) + "-" + Mid(CnpjCpo, 13, 2)
                GetCgcCpf = CnpjCpo
                MsgInvCgcCpf = True
                ValidarCgcCpf
                If InvCgcCpf = True Then
                    TxtDocumentoCnpjCpf.SetFocus
                    Exit Sub
                End If
            End If
            SQL = "SELECT COUNT(*) FROM CadFornecedor WHERE (CnpjCpf = " + AspTip + Cnpj + AspTip + " OR  CnpjCpf LIKE " + AspTip + Cpf + "%" + AspTip + ")"
            Set TblConsQtd = AbreTabela.SqlSELECT(SQL)
            If TblConsQtd(0) > 1 Then
                MsgBox "   Existem " + CStr(TblConsQtd(0)) + " Cnpj/Cpf deste Emitente" + Chr(13) + Chr(13) + "   Favor Consultar pelo GRID", vbExclamation, "Atenção  ! ! !"
                Set TblConsQtd = Nothing
                TransferGrid = "CNPJ" + Cnpj
                TxtDocumentoCnpjCpf = ""
                FocoPoint = True
                Set Foco = Me.TxtDocumentoEmitente
                FrmGridCadFornecedor.Show
            End If
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoCnpjCpf_LostFocus()
    TxtDocumentoCnpjCpf.BackColor = &H80000005
    If TxtDocumentoCnpjCpf = "" Then Exit Sub
    MensStatusBar ""
    If Opcao = "A" And CnpjEmitenteBase = TxtDocumentoCnpjCpf Then Exit Sub
    If Len(TxtDocumentoCnpjCpf) > 0 Then
        CnpjCpo = ""
        For A = 1 To Len(TxtDocumentoCnpjCpf)
            If Mid(TxtDocumentoCnpjCpf, A, 1) >= "0" And Mid(TxtDocumentoCnpjCpf, A, 1) <= "9" Then
                CnpjCpo = CnpjCpo + Mid(TxtDocumentoCnpjCpf, A, 1)
            End If
        Next A
        CnpjCpo = Right("0000000000000000" + CnpjCpo, 14)
        If Opcao = "A" And CnpjCpo = "0000000000000000" Then Exit Sub
        Cnpj = Mid(CnpjCpo, 1, 2) + "." + Mid(CnpjCpo, 3, 3) + "." + Mid(CnpjCpo, 6, 3) + "/" + Mid(CnpjCpo, 9, 4) + "-" + Mid(CnpjCpo, 13, 2)
        Cpf = Mid(CnpjCpo, 4, 3) + "." + Mid(CnpjCpo, 7, 3) + "." + Mid(CnpjCpo, 10, 3) + "-" + Mid(CnpjCpo, 13, 2)
        GetCgcCpf = CnpjCpo
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtDocumentoCnpjCpf.SetFocus
            Exit Sub
        End If
    End If
    SQL = "SELECT Codigo FROM CadFornecedor WHERE (CnpjCpf = " + AspTip + Cnpj + AspTip + " OR  CnpjCpf LIKE " + AspTip + Cpf + "%" + AspTip + ")"
    SQL = SQL + " AND Ativo = 'X'  ORDER BY Tipo,Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Cnpj/Cpf do Emitente Não Cadastrado", vbExclamation, "Atenção  ! ! !"
        TxtDocumentoCnpjCpf.SetFocus
        Set TblCons = Nothing
        Exit Sub
    End If
    TxtDocumentoEmitente = TblCons("Codigo")
    DescricaoDocumentoEmitente
    Set TblCons = Nothing
End Sub
Private Sub DescricaoDocumentoCnpjCpf()
    LblDocumentoEmitenteDescricao.ForeColor = &H80000012
    SQL = "SELECT * FROM CadFornecedor WHERE CnpjCpf = " + AspTip + TxtDocumentoCnpjCpf + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        CepPadrao = TblCons("Cep"): VerCepPadrao
        SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        Set TblConsCep = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCep.EOF) Then
            TxtDocumentoEmitente = TblCons("Codigo")
            LblDocumentoEmitenteDescricao.Caption = TblCons("Razao") + "/" + TblCons("Nome") + "-" + TblConsCep("UF")
            CreditoIcms = TblCons("CreditoIcms")
            CreditoIpi = TblCons("CreditoIpi")
            If MVal(TblCons("Cep")) = 0 Then
                MsgBox "Emitente com CEP Zerado!!!", vbCritical, "Atenção  ! ! !"
                TxtDocumentoEmitente.SetFocus
                Exit Sub
            End If
        Else
            LblDocumentoEmitenteDescricao.Caption = TblCons("Nome") + "-CEP N/CAD:" + TblCons("Cep") + "-" + Right(LblEmpresaDescricao.Caption, 2)
            LblDocumentoEmitenteDescricao.ForeColor = &HFF&
        End If
        Set TblConsCep = Nothing
    Else
        LblDocumentoEmitenteDescricao.Caption = ""
        If TxtDocumentoEmitente <> "" Then
            MsgBox "Emitente Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtDocumentoEmitente.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDocumentoEmitente_Change()
    If TxtDocumentoEmitente = "" Then LblDocumentoEmitenteDescricao = ""
End Sub
Private Sub TxtDocumentoEmitente_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDocumentoEmitente.SelStart = 0
    TxtDocumentoEmitente.SelLength = Len(TxtDocumentoEmitente)
    TxtDocumentoEmitente.BackColor = &H80000016
End Sub
Private Sub TxtDocumentoEmitente_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDocumentoEmitente = ""
        FocoPoint = True
        Set Foco = Me.TxtDocumentoEmitente
        FrmGridCadFornecedor.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDocumentoEmitente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDocumentoEmitente_LostFocus()
    TxtDocumentoEmitente.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDocumentoEmitente) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDocumentoEmitente: Mascara: TxtDocumentoEmitente = MCalcDac(MascRet)
        DescricaoDocumentoEmitente
    End If
End Sub
Private Sub DescricaoDocumentoEmitente()
    If TxtDocumentoEmitente = "" Then Exit Sub
    LblDocumentoEmitenteDescricao.ForeColor = &H80000012
    On Error Resume Next
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + AspTip + TxtDocumentoEmitente + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        CepPadrao = TblCons("Cep"): VerCepPadrao
        SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        Set TblConsCep = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCep.EOF) Then
            TxtDocumentoCnpjCpf = TblCons("CnpjCpf")
            LblDocumentoEmitenteDescricao.Caption = TblCons("Razao") + "/" + TblCons("Nome") + "-" + TblConsCep("UF")
            CreditoIcms = "": If Not (IsNull(TblCons("CreditoIcms"))) Then CreditoIcms = TblCons("CreditoIcms")
            CreditoIpi = "":  If Not (CreditoIpi = TblCons("CreditoIpi")) Then CreditoIcms = TblCons("CreditoIcms")
            ChkIcms.Value = 0: If CreditoIcms = "X" Then ChkIcms.Value = 1
            ChkIpi.Value = 0: If CreditoIpi = "X" Then ChkIpi.Value = 1
            If TipoEmpresa = "M" Then
                ChkIcms.Value = 0
                ChkIpi.Value = 0
            End If
            If Opcao = "I" Or Opcao = "A" Then
                If IsNull(TblCons("Ativo")) Then
                    Me.Hide
                    MsgBox "Emitente Desativado  !!!", vbCritical, "Atenção  ! ! !"
                    Me.Show
                    DoEvents
                    If Fisco = False Then
                        TxtDocumentoEmitente = ""
                        TxtDocumentoEmitente.SetFocus
                        Exit Sub
                    End If
                End If
            End If
            TipoFornecedor = TblCons("Tipo")
            TipoFornecedorSimples = MNull(TblCons("TipoSimples"))
            SQL = "SELECT RegEntrada FROM CadFornecedorTipo WHERE Codigo = " + AspTip + TipoFornecedor + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons("RegEntrada"))) Then
                TipoFornecedorLivro = True
                ObsFiscal(4) = ""
            Else
                ObsFiscal(4) = "FORNECEDOR NÃO PERMITE LANÇAMENTO"
                TipoFornecedorLivro = False
            End If
        Else
            LblDocumentoEmitenteDescricao.Caption = TblCons("Nome") + "-CEP N/CAD:" + TblCons("Cep") + "-" + Right(LblEmpresaDescricao.Caption, 2)
            LblDocumentoEmitenteDescricao.ForeColor = &HFF&
        End If
        Set TblConsCep = Nothing
        If FornecedorAnterior <> TxtDocumentoEmitente Then
            CmdProduto_Click (2)
        End If
        TabNavegacao.Tab = 1
    Else
        LblDocumentoEmitenteDescricao.Caption = ""
        If TxtDocumentoEmitente <> "" Then
            MsgBox "Emitente Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtDocumentoEmitente.SetFocus
        End If
    End If
    Set TblCons = Nothing
    CnpjEmitente = ""
    For A = 1 To Len(TxtDocumentoCnpjCpf)
        If Mid(TxtDocumentoCnpjCpf, A, 1) >= "0" And Mid(TxtDocumentoCnpjCpf, A, 1) <= "9" Then
            CnpjEmitente = CnpjEmitente + Mid(TxtDocumentoCnpjCpf, A, 1)
        End If
    Next A
    CnpjEmitente = Mid(Right("0000000000000000" + CnpjEmitente, 14), 1, 7)
    If MVal(TxtCfop) <> 0 And Not (Right(TxtCfop, 3) = "602" Or Right(TxtCfop, 3) = "604" Or Right(TxtCfop, 3) = "904" Or Right(TxtCfop, 3) = "949") And MVal(TxtTipoMovimento) <> 0 Then
        If MVal(CnpjEmpresa) <> 0 And MVal(Mid(CnpjEmitente, 1, 7)) <> 0 Then
            If TxtCfop <> "0000" Then
                If TxtTipoGems = "1" Then
                    If CnpjEmpresa = Mid(CnpjEmitente, 1, 7) Then
                        MsgBox UCase("Cnpj/Cpf não pode ser o da Empresa"), vbExclamation, "Atenção  ! ! !"
                        TabNavegacao.Tab = 1
                        TxtDocumentoCnpjCpf = ""
                        LblDocumentoEmitenteDescricao.Caption = ""
                        TxtDocumentoEmitente = ""
                        TxtDocumentoCnpjCpf.SetFocus
                        TxtTipoMovimento = ""
                        LblTipoMovimentoDescricao = ""
                        TxtCfop = ""
                        LblCfopDescricao = ""
                        Set TblCons = Nothing
                        Exit Sub
                    End If
                End If
                If TxtTipoGems = "2" Then
                    If CnpjEmpresa <> Mid(CnpjEmitente, 1, 7) Then
                        If EmpresaBasica <= "50" Then
                            MsgBox UCase("Cnpj/Cpf não pode ser diferente do da Empresa"), vbExclamation, "Atenção  ! ! !"
                            TabNavegacao.Tab = 1
                            TxtDocumentoCnpjCpf = ""
                            LblDocumentoEmitenteDescricao.Caption = ""
                            TxtDocumentoEmitente = ""
                            TxtTipoMovimento = ""
                            LblTipoMovimentoDescricao = ""
                            TxtCfop = ""
                            LblCfopDescricao = ""
                            TxtDocumentoCnpjCpf.SetFocus
                            Set TblCons = Nothing
                            Exit Sub
                        End If
                    End If
                End If
            End If
        End If
    End If
    TestaGnre
End Sub
Private Sub TxtTipoMovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TxtDocumento.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoMovimento_LostFocus()
    If TxtTipoMovimento = "" Then Exit Sub
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipoMovimento
    End If
    If EmpresaFixa <> "00" And (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "5" And TxtTipoMovimento = "777" Then
        MsgBox UCase("Tipo de Movimento não Autorizado - Use 888"), vbExclamation, "Atenção  ! ! !"
        Exit Sub
    End If
    If MVal(TxtCfop) <> 0 And Not (Right(TxtCfop, 3) = "602" Or Right(TxtCfop, 3) = "604" Or Right(TxtCfop, 3) = "904" Or Right(TxtCfop, 3) = "949") And MVal(TxtTipoMovimento) <> 0 Then
        If MVal(CnpjEmpresa) <> 0 And MVal(Mid(CnpjEmitente, 1, 7)) <> 0 And TxtTipoMovimento <> "403" Then
            If TxtTipoGems = "1" Then
                If CnpjEmpresa = Mid(CnpjEmitente, 1, 7) Then
                    MsgBox UCase("Cnpj/Cpf não pode ser o da Empresa"), vbExclamation, "Atenção  ! ! !"
                    TabNavegacao.Tab = 1
                    TxtDocumentoCnpjCpf = ""
                    LblDocumentoEmitenteDescricao.Caption = ""
                    TxtDocumentoEmitente = ""
                    TxtDocumentoCnpjCpf.SetFocus
                    TxtTipoMovimento = ""
                    LblTipoMovimentoDescricao = ""
                    TxtCfop = ""
                    LblCfopDescricao = ""
                    Set TblCons = Nothing
                    Exit Sub
                End If
            End If
            If TxtTipoGems = "2" Then
                If CnpjEmpresa <> Mid(CnpjEmitente, 1, 7) Then
                    MsgBox UCase("Cnpj/Cpf não pode ser diferente do da Empresa"), vbExclamation, "Atenção  ! ! !"
                    TabNavegacao.Tab = 1
                    TxtDocumentoCnpjCpf = ""
                    LblDocumentoEmitenteDescricao.Caption = ""
                    TxtDocumentoEmitente = ""
                    TxtTipoMovimento = ""
                    LblTipoMovimentoDescricao = ""
                    TxtCfop = ""
                    LblCfopDescricao = ""
                    If TxtDocumentoCnpjCpf.Enabled = True Then
                        TxtDocumentoCnpjCpf.SetFocus
                    End If
                    Set TblCons = Nothing
                    Exit Sub
                End If
            End If
        End If
    End If
    If TxtTipoGems <> "1" Then BloqCompra = False
    If BloqCompra = True Then
        '****************************************************************************************************************************
        If Trim(TxtPedido) = "" Then
            Me.Hide
            MsgBox "     OBRIGATORIO INFORMAR" + Chr(13) + Chr(13) + "   NUMERAÇÃO DOS PEDIDOS ." + Chr(13) + Chr(13) + "EX:123/5475-Separado por Barras", vbExclamation, "Atenção  ! ! !"
            Me.Show: DoEvents
            TabNavegacao.Tab = 0
            TxtPedido.SetFocus
            Exit Sub
        End If
        '****************************************************************************************************************************
    End If
End Sub
Private Sub DescricaoTipoMovimento()
    If TxtTipoMovimento = "" Then Exit Sub
    CfopAnterior = TxtCfop
    Pagar = False
    FraPagarPrincipal.Enabled = False
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
    If TblConsTipo.EOF Then
        Me.Hide
        MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção  ! ! !"
        Me.Show: DoEvents
        TxtTipoMovimento.SetFocus
        Exit Sub
    End If
    If TxtEmpresa <= "50" And TxtDocumentoEspecie = "" Then
       TxtDocumentoEspecie = MNull(TblConsTipo("DocumentoEspecie"))
    End If
    BloqCompra = False
    If Not (IsNull(TblConsTipo("BloqCompra"))) Then
        BloqCompra = True
    End If
    If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
        If TblConsTipo("Pagar") = "X" Then
            Pagar = True
            FraPagarPrincipal.Enabled = True
        End If
        If MVal(TblConsTipo("TipoPagamento")) <> 0 Then
            TxtTipoMovimentoPg = TblConsTipo("TipoPagamento")
            DescricaoTipoMovimentoPg
        Else
            If TxtDocumentoEmitente <> "" Then
                SQL = "SELECT TipoPagamento FROM CadFornecedor WHERE Codigo = " + AspTip + TxtDocumentoEmitente + AspTip
                Set TblConsTmp = AbreTabela.SqlSELECT(SQL)
                TxtTipoMovimentoPg = TblConsTmp("TipoPagamento")
                DescricaoTipoMovimentoPg
                Set TblConsTmp = Nothing
            End If
        End If
    End If
    If Not (TblConsTipo.EOF) Then
        If Not (IsNull(Trim(TblConsTipo("TipoGems")))) Then
            Okk = False
            For A = 1 To 10
                If Mid(TblConsTipo("TipoGems"), A, 1) = "X" And A = MVal(TxtTipoGems) Then Okk = True: Exit For
            Next A
            If Okk = False Then
                If TxtTipoGems = "1" Then Txto = "1-COMPRAS"
                If TxtTipoGems = "2" Then Txto = "2-TRANSFERÊNCIAS"
                If TxtTipoGems = "3" Then Txto = "3-ENTRADAS DIVERSAS"
                If TxtTipoGems = "4" Then Txto = "4-SAÍDAS DIVERSAS"
                If TxtTipoGems = "5" Then Txto = "5-INVERTÁRIO"
                If TxtTipoGems = "6" Then Txto = "6-DEVOLUÇÕES"
                If TxtTipoGems = "7" Then Txto = "7-SAÍDAS VENDAS"
                If TxtTipoGems = "8" Then Txto = "8-DISTRIBUIÇÃO"
                MsgBox UCase("Tipo de Movimento Não AUTORIZADO" + Chr(13) + Chr(13) + " Para " + Txto), vbCritical, "Atenção  ! ! !"
                TxtTipoMovimento.SetFocus
                Exit Sub
            End If
        End If
    End If
    If Right(TblConsTipo("Cfop"), 3) = "601" Or Right(TblConsTipo("Cfop"), 3) = "604" Then
        '************************************************************************************************************************
        SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresaEntrada + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        CnpjEmp = TblCons("Cnpj")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM CadFornecedor  WHERE CnpjCpf = " + MSqlStr(CnpjEmp) + " ORDER BY Tipo,Codigo"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtDocumentoCnpjCpf = CnpjEmp
        TxtDocumentoEmitente = TblCons("Codigo")
        Set TblCons = Nothing
        '************************************************************************************************************************
        DescricaoDocumentoEmitente
    End If
    If Left(TblConsTipo("Cfop"), 1) = "E" Then
        TipoMovimentoEntrada = True
        ObsFiscal(1) = ""
    Else
        TipoMovimentoEntrada = False
        ObsFiscal(1) = "TIPO NÃO É ENTRADA FISCAL"
    End If
    If Not (IsNull(TblConsTipo("Contabilidade"))) Then
        TipoContabil = True
        ObsFiscal(3) = ""
    Else
        TipoContabil = False
        ObsFiscal(3) = "TIPO NÃO É CONTÁBIL"
    End If
    If Not (TblConsTipo.EOF) Then
        CfopSt = "X" + MNull(TblConsTipo("CfopSt"))
        LblTipoMovimentoDescricao.Caption = TblConsTipo("Nome") + " Gr-D:" + Left(MNull(TblConsTipo("Debite")), 1) + " C:" + Left(MNull(TblConsTipo("Credite")), 1)
        If Not (IsNull(TblConsTipo("Pagar"))) Then
            LblTipoMovimentoDescricao.Caption = LblTipoMovimentoDescricao.Caption + " Pagar:S"
            PagarObrigatorio = True
            LblTipoMovimentoPg.Visible = True
            TxtTipoMovimentoPg.Visible = True
            LblTipoMovimentoPgDescricao.Visible = True
            TxtPrazo.Visible = True
            LblPrazo.Visible = True
            LblPrazObs.Visible = True
            If Opcao = "I" And CaminhoOracle <> "MIALICH" Then TxtPagarCalcular = "X"
        Else
            LblTipoMovimentoDescricao.Caption = LblTipoMovimentoDescricao.Caption + " Pagar:N"
            PagarObrigatorio = False
            LblTipoMovimentoPg.Visible = False
            TxtTipoMovimentoPg.Visible = False
            LblTipoMovimentoPgDescricao.Visible = False
            TxtPrazo.Visible = False
            LblPrazo.Visible = False
            LblPrazObs.Visible = False
            If Opcao = "I" Then TxtPagarCalcular = ""
        End If
        AplicacaoObrigatoria = False
        If Left(TblConsTipo("Debite"), 1) = "3" Or Left(TblConsTipo("Credite"), 1) = "3" Or Left(TblConsTipo("Credite"), 1) = "4" Then
            AplicacaoObrigatoria = True
        End If
        If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
            If TxtCf = "" Or Opcao = "I" Then
                TxtCf = TblConsTipo("CF")
            End If
        End If
        If TxtTipoGems = "1" Or (TxtTipoGems = "2" And Left(TblConsTipo("Cfop"), 1) = "E") Or TxtTipoGems = "3" Then
            If Right(LblDocumentoEmitenteDescricao, 2) = Right(LblEmpresaDescricao, 2) Then
                TxtCfop = "1" + Mid(TblConsTipo("Cfop"), 2)
            Else
                TxtCfop = "2" + Mid(TblConsTipo("Cfop"), 2)
            End If
            If Right(Trim(LblDocumentoEmitenteDescricao), 1) = "-" Then TxtCfop = "1" + Mid(TblConsTipo("Cfop"), 2)
        End If
        If (TxtTipoGems = "2" And Left(TblConsTipo("Cfop"), 1) = "S") Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Then
            If Right(LblDocumentoEmitenteDescricao, 2) = Right(LblEmpresaDescricao, 2) Then
                TxtCfop = "5" + Mid(TblConsTipo("Cfop"), 2)
            Else
                TxtCfop = "6" + Mid(TblConsTipo("Cfop"), 2)
            End If
            If Right(Trim(LblDocumentoEmitenteDescricao), 1) = "-" Then TxtCfop = "5" + Mid(TblConsTipo("Cfop"), 2)
        End If
        If (Left(TblConsTipo("Cfop"), 1) = "E" And Not (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Then
            If Right(LblDocumentoEmitenteDescricao, 2) = Right(LblEmpresaDescricao, 2) Then
                TxtCfop = "1" + Mid(TblConsTipo("Cfop"), 2)
            Else
                TxtCfop = "2" + Mid(TblConsTipo("Cfop"), 2)
            End If
            If Right(Trim(LblDocumentoEmitenteDescricao), 1) = "-" Then TxtCfop = "1" + Mid(TblConsTipo("Cfop"), 2)
        End If
        If TxtCfop = "" Then TxtCfop = TblConsTipo("Cfop")
        If TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
            LblCfopDescricao.Caption = ""
            TxtContabilCalcular = ""
            If TxtTipoMovimento = "001" Then TxtContabilCalcular = "X"
            TxtFiscaisCalcular = ""
            TxtCfop = "0000"
            DoEvents
        End If
        If TxtEmpresa <= "50" Then
            If TxtTipoGems = "2" Then
                If Not (Right(TxtCfop, 3) = "151" Or Right(TxtCfop, 3) = "152" Or Right(TxtCfop, 3) = "409" Or Right(TxtCfop, 3) = "552" Or Right(TxtCfop, 3) = "557") Then
                    MsgBox "Cfop " + "[?" + Right(TblConsTipo("Cfop"), 3) + "] do Tipo de Movimento não é de Transferência", vbExclamation, "Atenção  ! ! !"
                    TxtTipoMovimento.SetFocus
                End If
            End If
        End If
        If TxtEmpresa > "50" Then TxtCfop = "0000"
        MascTip = "####": MascCpo = TxtCfop: Mascara: TxtCfop = MascRet
        '************************************************************************************************************************
        If Not IsNull(TblConsTipo("Receber")) Then Receber = True Else Receber = False
        If Not IsNull(TblConsTipo("Pagar")) Then Receber = False
        If Receber = False Then
            LblReceber.Visible = False
            TxtAReceber.Visible = False
        Else
            LblReceber.Visible = True
            TxtAReceber.Visible = True
        End If
        '************************************************************************************************************************
    Else
        CfopSt = "0000"
        LblTipoMovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblConsTipo = Nothing
    If Val(Mid(TxtCfop, 2)) = 0 Then TxtCfop = "0000"
    If Not (Opcao = "I" Or Opcao = "A") Then TxtCfop = CfopAnterior
    DescricaoCfop
    CfopSt = Left(TxtCfop, 1) + Mid(CfopSt, 2)
    DescricaoCF
End Sub
Private Sub TxtTipoMovimentoPg_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimentoPg.SelStart = 0
    TxtTipoMovimentoPg.SelLength = Len(TxtTipoMovimentoPg)
    TxtTipoMovimentoPg.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimentoPg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimentoPg = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimentoPg
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimentoPg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoMovimentoPg_LostFocus()
    TxtTipoMovimentoPg.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimentoPg) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimentoPg: Mascara: TxtTipoMovimentoPg = MascRet
        DescricaoTipoMovimentoPg
    End If
End Sub
Private Sub DescricaoTipoMovimentoPg()
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoMovimentoPg + AspTip
    Set TblConsTipMov = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTipMov.EOF) Then
        LblTipoMovimentoPgDescricao.Caption = TblConsTipMov("Nome")
    Else
        LblTipoMovimentoPgDescricao.Caption = ""
        If TxtTipoMovimentoPg <> "" Then
            MsgBox "TipoMovimentoPg Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtTipoMovimentoPg.SetFocus
        End If
    End If
    Set TblConsTipMov = Nothing
End Sub
Private Sub TxtCfop_Change()
    If TxtRegistro = "" Then Exit Sub
    If TxtCfop = "0000" Then ObsFiscal(0) = "LANÇAMENTO SEM CFOP" Else ObsFiscal(0) = ""
End Sub
Private Sub TxtCfop_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtValorContabil.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        If TxtEmpresa > "50" Then TxtCfop = "0000"
        MascTip = "####": MascCpo = TxtCfop: Mascara: TxtCfop = MascRet
        DescricaoCfop
    End If
    If TxtCfop = "0000" Then
        TxtIpi = "0,00"
        TxtIcms = "0,00"
        TxtIcmsDevido = "0,00"
        TxtIcmsSt = "0,00"
        TxtSegFrete = "0,00"
        TxtDespAces = "0,00"
        TxtDesconto = "0,00"
        TxtDescontoProduto = "0,00"
        TxtDespDiversas = "0,00"
        TxtDespDiversasTr = "0,00"
        TxtBaseIpi = "0,00"
        TxtBaseIcms = "0,00"
        TxtIcmsBaseFonte = "0,00"
        TxtPautaFiscal = "0,00"
    End If
    If MVal(TxtCfop) <> 0 And Not (Right(TxtCfop, 3) = "602" Or Right(TxtCfop, 3) = "604" Or Right(TxtCfop, 3) = "904" Or Right(TxtCfop, 3) = "949") And MVal(TxtTipoMovimento) <> 0 Then
        If MVal(CnpjEmpresa) <> 0 And MVal(Mid(CnpjEmitente, 1, 7)) <> 0 Then
            If TxtTipoGems = "1" Then
                If CnpjEmpresa = Mid(CnpjEmitente, 1, 7) Then
                    MsgBox UCase("Cnpj/Cpf não pode ser o da Empresa"), vbExclamation, "Atenção  ! ! !"
                    TabNavegacao.Tab = 1
                    TxtDocumentoCnpjCpf = ""
                    LblDocumentoEmitenteDescricao.Caption = ""
                    TxtDocumentoEmitente = ""
                    TxtDocumentoCnpjCpf.SetFocus
                    TxtTipoMovimento = ""
                    LblTipoMovimentoDescricao = ""
                    TxtCfop = ""
                    LblCfopDescricao = ""
                    Set TblCons = Nothing
                    Exit Sub
                End If
            End If
            If TxtTipoGems = "2" Then
                If CnpjEmpresa <> Mid(CnpjEmitente, 1, 7) Then
                    MsgBox UCase("Cnpj/Cpf não pode ser diferente do da Empresa"), vbExclamation, "Atenção  ! ! !"
                    TabNavegacao.Tab = 1
                    TxtDocumentoCnpjCpf = ""
                    LblDocumentoEmitenteDescricao.Caption = ""
                    TxtDocumentoEmitente = ""
                    TxtDocumentoCnpjCpf.SetFocus
                    TxtTipoMovimento = ""
                    LblTipoMovimentoDescricao = ""
                    TxtCfop = ""
                    LblCfopDescricao = ""
                    Set TblCons = Nothing
                    Exit Sub
                End If
            End If
        End If
    End If
End Sub
Private Sub DescricaoCfop()
    If TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        TxtCfop = "0000"
        LblCfopDescricao.Caption = ""
        Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM LivCfop WHERE Codigo = " + AspTip + TxtCfop + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfopDescricao = Left(TblCons("Nome"), 25)
    Else
        LblCfopDescricao.Caption = ""
        If TxtCfop <> "" Then
            MsgBox "Cfop Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtCfop = ""
            TxtTipoMovimento = ""
            LblTipoMovimentoDescricao = ""
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCf_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCf.SelStart = 0
    TxtCf.SelLength = Len(TxtCf)
    TxtCf.BackColor = &H80000016
End Sub
Private Sub TxtCf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCf = ""
        FocoPoint = True
        Set Foco = Me.TxtCf
        FrmGridCadBancoCf.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}: Exit Sub"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCf_LostFocus()
    TxtCf.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCf) <> 0 Then
        MascTip = "#######": MascCpo = TxtCf: Mascara: TxtCf = MascRet
        DescricaoCF
    End If
End Sub
Private Sub DescricaoCF()
    On Error Resume Next
    SQL = "SELECT * FROM CadBancoCf WHERE Codigo = " + AspTip + TxtCf + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCFDescricao = TblCons("Nome")
    Else
        LblCFDescricao.Caption = ""
        If TxtCf <> "" Then
            MsgBox "CF Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtCf = ""
            TxtTipoMovimento = ""
            LblTipoMovimentoDescricao = ""
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtIpi_GotFocus()
    TxtIpi.SelStart = 0
    TxtIpi.SelLength = Len(TxtIpi)
    TxtIpi.BackColor = &H80000016
End Sub
Private Sub TxtIpi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpi_LostFocus()
    TxtIpi.BackColor = &H80000005
    If Len(TxtIpi) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIpi: Mascara: TxtIpi = MascRet
    End If
End Sub
Private Sub TxtIcms_GotFocus()
    TxtIcms.SelStart = 0
    TxtIcms.SelLength = Len(TxtIcms)
    TxtIcms.BackColor = &H80000016
End Sub
Private Sub TxtIcms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcms_LostFocus()
    TxtIcms.BackColor = &H80000005
    If Len(TxtIcms) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcms: Mascara: TxtIcms = MascRet
    End If
End Sub
Private Sub TxtIcmsDevido_GotFocus()
    TxtIcmsDevido.SelStart = 0
    TxtIcmsDevido.SelLength = Len(TxtIcmsDevido)
    TxtIcmsDevido.BackColor = &H80000016
End Sub
Private Sub TxtIcmsDevido_Keydown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsDevido_Keypress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsDevido_Lostfocus()
    TxtIcmsDevido.BackColor = &H80000005
    If Len(TxtIcmsDevido) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsDevido: Mascara: TxtIcmsDevido = MascRet
    End If
End Sub
Private Sub TxtSegFrete_GotFocus()
    TxtSegFrete.SelStart = 0
    TxtSegFrete.SelLength = Len(TxtSegFrete)
    TxtSegFrete.BackColor = &H80000016
End Sub
Private Sub TxtSegFrete_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSegFrete_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSegFrete_LostFocus()
    TxtSegFrete.BackColor = &H80000005
    If Len(TxtSegFrete) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtSegFrete: Mascara: TxtSegFrete = MascRet
    End If
End Sub
Private Sub TxtDespAces_GotFocus()
    TxtDespAces.SelStart = 0
    TxtDespAces.SelLength = Len(TxtDespAces)
    TxtDespAces.BackColor = &H80000016
End Sub
Private Sub TxtDespAces_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDespAces_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDespAces_LostFocus()
    TxtDespAces.BackColor = &H80000005
    If Len(TxtDespAces) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDespAces: Mascara: TxtDespAces = MascRet
    End If
End Sub
Private Sub TxtDesconto_GotFocus()
    TxtDesconto.SelStart = 0
    TxtDesconto.SelLength = Len(TxtDesconto)
    TxtDesconto.BackColor = &H80000016
End Sub
Private Sub TxtDesconto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDesconto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDesconto_LostFocus()
    TxtDesconto.BackColor = &H80000005
    If Len(TxtDesconto) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDesconto: Mascara: TxtDesconto = MascRet
    End If
    MascTip = "999999999999#,##": MascCpo = MVal(TxtValorContabil) - MVal(TxtDesconto) - MVal(TxtDespDiversas) - MVal(TxtDespDiversasTr): Mascara: TxtValorTotal = MascRet
End Sub
Private Sub TxtDescontoProduto_GotFocus()
    TxtDescontoProduto.SelStart = 0
    TxtDescontoProduto.SelLength = Len(TxtDescontoProduto)
    TxtDescontoProduto.BackColor = &H80000016
End Sub
Private Sub TxtDescontoProduto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescontoProduto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescontoProduto_LostFocus()
    TxtDescontoProduto.BackColor = &H80000005
    If Len(TxtDescontoProduto) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDescontoProduto: Mascara: TxtDescontoProduto = MascRet
    End If
End Sub
Private Sub TxtDespDiversas_GotFocus()
    TxtDespDiversas.SelStart = 0
    TxtDespDiversas.SelLength = Len(TxtDespDiversas)
    TxtDespDiversas.BackColor = &H80000016
End Sub
Private Sub TxtDespDiversas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDespDiversas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CalculoTotal = True: AlteradoCalculoOk = True: CalcularTotal
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDespDiversas_LostFocus()
    TxtDespDiversas.BackColor = &H80000005
    If Len(TxtDespDiversas) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDespDiversas: Mascara: TxtDespDiversas = MascRet
        CalculoTotal = True: AlteradoCalculoOk = True: CalcularTotal
    End If
End Sub
Private Sub TxtDespDiversasTr_GotFocus()
    TxtDespDiversasTr.SelStart = 0
    TxtDespDiversasTr.SelLength = Len(TxtDespDiversasTr)
    TxtDespDiversasTr.BackColor = &H80000016
End Sub
Private Sub TxtDespDiversasTr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDespDiversasTr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CalculoTotal = True: AlteradoCalculoOk = True: CalcularTotal
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDespDiversasTr_LostFocus()
    TxtDespDiversasTr.BackColor = &H80000005
    If Len(TxtDespDiversasTr) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtDespDiversasTr: Mascara: TxtDespDiversasTr = MascRet
        CalculoTotal = True: AlteradoCalculoOk = True: CalcularTotal
    End If
End Sub
Private Sub TxtBaseipi_GotFocus()
    TxtBaseIpi.SelStart = 0
    TxtBaseIpi.SelLength = Len(TxtBaseIpi)
    TxtBaseIpi.BackColor = &H80000016
End Sub
Private Sub TxtBaseipi_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseipi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseipi_LostFocus()
    TxtBaseIpi.BackColor = &H80000005
    If Len(TxtBaseIpi) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtBaseIpi: Mascara: TxtBaseIpi = MascRet
    End If
End Sub
Private Sub TxtPautaFiscal_GotFocus()
    TxtPautaFiscal.SelStart = 0
    TxtPautaFiscal.SelLength = Len(TxtPautaFiscal)
    TxtPautaFiscal.BackColor = &H80000016
End Sub
Private Sub TxtPautaFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPautaFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPautaFiscal_LostFocus()
    TxtPautaFiscal.BackColor = &H80000005
    If Len(TxtPautaFiscal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtPautaFiscal: Mascara: TxtPautaFiscal = MascRet
    End If
End Sub
Private Sub TxtAReceber_GotFocus()
    TxtAReceber.SelStart = 0
    TxtAReceber.SelLength = Len(TxtAReceber)
    TxtAReceber.BackColor = &H80000016
End Sub
Private Sub TxtAReceber_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAReceber_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAReceber_LostFocus()
    TxtAReceber.BackColor = &H80000005
    If Len(TxtAReceber) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtAReceber: Mascara: TxtAReceber = MascRet
    End If
End Sub
Private Sub TxtBaseicms_GotFocus()
    TxtBaseIcms.SelStart = 0
    TxtBaseIcms.SelLength = Len(TxtBaseIcms)
    TxtBaseIcms.BackColor = &H80000016
End Sub
Private Sub TxtBaseicms_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseicms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBaseicms_LostFocus()
    TxtBaseIcms.BackColor = &H80000005
    If Len(TxtBaseIcms) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtBaseIcms: Mascara: TxtBaseIcms = MascRet
    End If
End Sub
Private Sub TxtIcmsSt_GotFocus()
    TxtIcmsSt.SelStart = 0
    TxtIcmsSt.SelLength = Len(TxtIcmsSt)
    TxtIcmsSt.BackColor = &H80000016
End Sub
Private Sub TxtIcmsSt_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsSt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsSt_LostFocus()
    TxtIcmsSt.BackColor = &H80000005
    If Len(TxtIcmsSt) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsSt: Mascara: TxtIcmsSt = MascRet
        CalculoTotal = True: CalcularTotal
    End If
    TxtIcmsStProd = TxtIcmsSt
End Sub
Private Sub TxtIcmsStProd_GotFocus()
    TxtIcmsStProd.SelStart = 0
    TxtIcmsStProd.SelLength = Len(TxtIcmsStProd)
    TxtIcmsStProd.BackColor = &H80000016
End Sub
Private Sub TxtIcmsStProd_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsStProd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsStProd_LostFocus()
    TxtIcmsStProd.BackColor = &H80000005
    If Len(TxtIcmsStProd) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsStProd: Mascara: TxtIcmsStProd = MascRet
        TxtIcmsSt = TxtIcmsStProd
        CalculoTotal = True: CalcularTotal
    End If
End Sub
Private Sub TxtIcmsBaseFonte_GotFocus()
    TxtIcmsBaseFonte.SelStart = 0
    TxtIcmsBaseFonte.SelLength = Len(TxtIcmsBaseFonte)
    TxtIcmsBaseFonte.BackColor = &H80000016
End Sub
Private Sub TxtIcmsBaseFonte_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsBaseFonte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        AlteradoCalculoOk = True
        TabNavegacao.Tab = 3
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcmsBaseFonte_LostFocus()
    TxtIcmsBaseFonte.BackColor = &H80000005
    If Len(TxtIcmsBaseFonte) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtIcmsBaseFonte: Mascara: TxtIcmsBaseFonte = MascRet
    End If
End Sub
Private Sub TxtValorContabil_GotFocus()
    TxtValorContabil.SelStart = 0
    TxtValorContabil.SelLength = Len(TxtValorContabil)
    TxtValorContabil.BackColor = &H80000016
End Sub
Private Sub TxtValorContabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorContabil_LostFocus()
    TxtValorContabil.BackColor = &H80000005
    If Len(TxtValorContabil) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorContabil: Mascara: TxtValorContabil = MascRet
    End If
    MascTip = "999999999999#,##": MascCpo = MVal(TxtValorContabil) - MVal(TxtDesconto) - MVal(TxtDespDiversas) - MVal(TxtDespDiversasTr): Mascara: TxtValorTotal = MascRet
End Sub
Private Sub TxtValorTotal_GotFocus()
    If MVal(TxtValorTotal) = 0 Then TxtValorTotal = TxtValorContabil
    TxtValorTotal.SelStart = 0
    TxtValorTotal.SelLength = Len(TxtValorTotal)
    TxtValorTotal.BackColor = &H80000016
End Sub
Private Sub TxtValorTotal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorTotal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If BotaoGravarOk = True Then
            BotaoGravarOk = False
            Botao_Gravar
            Exit Sub
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorTotal_LostFocus()
    TxtValorTotal.BackColor = &H80000005
    If Len(TxtValorTotal) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtValorTotal: Mascara: TxtValorTotal = MascRet
        If Receber = False Then TxtAReceber = "0,00"
    End If
End Sub
Private Sub TxtAplicacao_GotFocus()
    TxtAplicacao.SelStart = 0
    TxtAplicacao.SelLength = Len(TxtAplicacao)
    TxtAplicacao.BackColor = &H80000016
End Sub
Private Sub TxtAplicacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAplicacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Not (TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8") Then
            If FraPagarPrincipal.Enabled = True Then
                CalcularPagar
                TabNavegacao.Tab = 4
                TxtGridPagar(0).SetFocus
                Exit Sub
            Else
                TabNavegacao.Tab = 5
                TxtGridFiscais(0).SetFocus
                Exit Sub
            End If
        Else
            Botao_Gravar
        End If
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAplicacao_LostFocus()
    TxtAplicacao.BackColor = &H80000005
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
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = 2
        CmdProduto(0).SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtUsuarioCadastro_GotFocus()
    TxtUsuarioCadastro.SelStart = 0
    TxtUsuarioCadastro.SelLength = Len(TxtUsuarioCadastro)
    TxtUsuarioCadastro.BackColor = &H80000016
End Sub
Private Sub TxtUsuarioCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtUsuarioCadastro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = 1
        If TxtDocumentoCnpjCpf.Enabled = True And TxtDocumentoCnpjCpf.Visible = True Then
            TxtDocumentoCnpjCpf.SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUsuarioCadastro_LostFocus()
    TxtUsuarioCadastro.BackColor = &H80000005
End Sub
Private Sub TxtConferidoOk_DblClick()
    If TxtConferidoOk.Locked = True Then Exit Sub
    If Trim(TxtConferidoOk) = "" Then TxtConferidoOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtConferidoOk = "X" Then TxtConferidoOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtConferidoOk_GotFocus()
    TxtConferidoOk.SelStart = 0
    TxtConferidoOk.SelLength = Len(TxtConferidoOk)
    TxtConferidoOk.BackColor = &H80000016
End Sub
Private Sub TxtConferidoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConferidoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtConferidoOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtConferidoOk_LostFocus()
    TxtConferidoOk.BackColor = &H80000005
End Sub
Private Sub TxtEtiquetaOk_DblClick()
    If TxtEtiquetaOk.Locked = True Then Exit Sub
    If Trim(TxtEtiquetaOk) = "" Then TxtEtiquetaOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtEtiquetaOk = "X" Then TxtEtiquetaOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEtiquetaOk_GotFocus()
    TxtEtiquetaOk.SelStart = 0
    TxtEtiquetaOk.SelLength = Len(TxtEtiquetaOk)
    TxtEtiquetaOk.BackColor = &H80000016
End Sub
Private Sub TxtEtiquetaOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEtiquetaOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtEtiquetaOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtEtiquetaOk_LostFocus()
    TxtEtiquetaOk.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueOk_Change()
    If TxtEstoqueOk = "" Then Exit Sub
    If TxtEstoqueOk.Locked = True Then Exit Sub
End Sub
Private Sub TxtEstoqueOk_DblClick()
    If TxtEstoqueOk = "" Then Exit Sub
    If Trim(TxtEstoqueOk) = "" Then TxtEstoqueOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtEstoqueOk = "X" Then
        SQL = " SELECT Registro FROM EstMovimentoMor " + Chr(13)
        SQL = SQL + " WHERE GEMS = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Me.Hide
            MsgBox "Já Efetivado no Arquivo Morto - Desefetivação Impossível ...", vbExclamation, "Atenção  ! ! !"
            Me.Show: DoEvents
            Sendkeys "{TAB}"
            Set TblCons = Nothing
            Exit Sub
        Else
           Set TblCons = Nothing
           TxtEstoqueOk = ""
           Sendkeys "{TAB}"
           Exit Sub
        End If
    End If
End Sub
Private Sub TxtEstoqueOk_GotFocus()
    If TxtEstoqueOk = "" Then Exit Sub
    TxtEstoqueOk.SelStart = 0
    TxtEstoqueOk.SelLength = Len(TxtEstoqueOk)
    TxtEstoqueOk.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If TxtEstoqueOk = "" Then Exit Sub
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoqueOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtEstoqueOk = "" Then Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtEstoqueOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtEstoqueOk_LostFocus()
    If TxtEstoqueOk = "" Then Exit Sub
    TxtEstoqueOk.BackColor = &H80000005
End Sub
Private Sub TxtEstoqueFiscalOk_Change()
    If TxtEstoqueFiscalOk = "" Then Exit Sub
    If TxtEstoqueFiscalOk.Locked = True Then Exit Sub
End Sub
Private Sub TxtEstoqueFiscalOk_DblClick()
    If TxtEstoqueFiscalOk = "" Then Exit Sub
    If Trim(TxtEstoqueFiscalOk) = "" Then TxtEstoqueFiscalOk = "X": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtEstoqueFiscalOk_GotFocus()
    If TxtEstoqueFiscalOk = "" Then Exit Sub
    TxtEstoqueFiscalOk.SelStart = 0
    TxtEstoqueFiscalOk.SelLength = Len(TxtEstoqueFiscalOk)
    TxtEstoqueFiscalOk.BackColor = &H80000016
End Sub
Private Sub TxtEstoqueFiscalOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If TxtEstoqueFiscalOk = "" Then Exit Sub
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEstoqueFiscalOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtEstoqueFiscalOk = "" Then Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtEstoqueFiscalOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtEstoqueFiscalOk_LostFocus()
    If TxtEstoqueFiscalOk = "" Then Exit Sub
    TxtEstoqueFiscalOk.BackColor = &H80000005
End Sub
Private Sub TxtPagarOk_DblClick()
    If TxtPagarOk.Locked = True Then Exit Sub
    If Trim(TxtPagarOk) = "" Then TxtPagarOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtPagarOk = "X" Then TxtPagarOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPagarOk_GotFocus()
    TxtPagarOk.SelStart = 0
    TxtPagarOk.SelLength = Len(TxtPagarOk)
    TxtPagarOk.BackColor = &H80000016
End Sub
Private Sub TxtPagarOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPagarOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtPagarOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtPagarOk_LostFocus()
    TxtPagarOk.BackColor = &H80000005
    If TxtPagarOk = "" Then
        SQL = " SELECT Count(*) FROM CapProcesso  " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " (PagamentoData IS NOT NULL " + Chr(13)
        SQL = SQL + " ) " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " GemRegistro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            MsgBox UCase("Já existe " + CStr(TblCons(0)) + " Processos Pagos" + Chr(13) + Chr(13) + " Impossivel desefetiva-lo ..."), vbCritical, "Atenção !!!"
            TxtPagarOk = "X"
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtReceberOk_DblClick()
    If TxtReceberOk.Locked = True Then Exit Sub
    If Trim(TxtReceberOk) = "" Then TxtReceberOk = "X": Sendkeys "{TAB}": Exit Sub
    If TxtReceberOk = "X" Then TxtReceberOk = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtReceberOk_GotFocus()
    TxtReceberOk.SelStart = 0
    TxtReceberOk.SelLength = Len(TxtReceberOk)
    TxtReceberOk.BackColor = &H80000016
End Sub
Private Sub TxtReceberOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtReceberOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtReceberOk_DblClick: KeyAscii = 0
End Sub
Private Sub TxtReceberOk_LostFocus()
    TxtReceberOk.BackColor = &H80000005
End Sub
Private Sub TxtCCustoRat_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCCustoRat.SelStart = 0
    TxtCCustoRat.SelLength = Len(TxtCCustoRat)
    TxtCCustoRat.BackColor = &H80000016
End Sub
Private Sub TxtCCustoRat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCCustoRat = ""
        FocoPoint = True
        Set Foco = Me.TxtCCustoRat
        FrmGridGerCCustoRat.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCCustoRat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtCCustoRat = "" Then
            TxtCCustoRat.SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCCustoRat_LostFocus()
    TxtCCustoRat.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCCustoRat) <> 0 Then
        MascTip = "#####": MascCpo = TxtCCustoRat: Mascara: TxtCCustoRat = MascRet
        DescricaoCCustoRat
    End If
End Sub
Private Sub DescricaoCCustoRat()
    On Error Resume Next
    SQL = "SELECT * FROM GerCCustoRat WHERE Codigo = " + AspTip + TxtCCustoRat + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCCustoRatDescricao.Caption = TblCons("Nome")
    Else
        LblCCustoRatDescricao.Caption = ""
        If TxtCCustoRat <> "" Then
            MsgBox "Rateio Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtCCustoRat.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdCCustoRat_Click()
    If Not (TxtTipoGems = "1" Or TxtTipoGems = "4") Then Exit Sub
    If TxtRegistro = "" Then Exit Sub
    If TxtCCustoRat = "" Then Exit Sub
    Msg = MsgBox("Deseja CALCULAR rateio baseado em " + LblCCustoRatDescricao + "  ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then Exit Sub
    SQL = " DELETE EstGemsAplicacaoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    VlrSdo = MVal(TxtValorContabil)
    PerTot = 100
    '****************************************************************************************************************************
    SQL = "SELECT * FROM  GerCCustoRatItem WHERE Codigo = " + AspTip + TxtCCustoRat + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            PerTot = PerTot - TblCons("Percentual")
            If PerTot <= 0 Then
                Vlr = VlrSdo
            Else
                Vlr = Int(MVal(TxtValorContabil) * TblCons("Percentual")) / 100
                VlrSdo = VlrSdo - Vlr
            End If
            '********************************************************************************************************************
            SQL = "INSERT INTO EstGemsAplicacaoTmp (" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "CCusto," + Chr(13)
            SQL = SQL + "TipoMovimento," + Chr(13)
            SQL = SQL + "Fator, " + Chr(13)
            SQL = SQL + "Percentual, " + Chr(13)
            SQL = SQL + "Valor)" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblCons("CCusto")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblCons("TipoMovimento")) + "," + Chr(13)
            SQL = SQL + MSqlNum(Vlr) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblCons("Percentual")) + "," + Chr(13)
            SQL = SQL + MSqlNum(Vlr) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    DisplayAplicacao
End Sub
Private Sub LblNavegacaoDescricao()
    Texto = "REG:" + TxtRegistro + "     DATA:" + TxtData + "     "
    If TxtTipoGems = "1" Then Texto = Texto + "1-COMPRAS"
    If TxtTipoGems = "2" Then Texto = Texto + "2-TRANSFERÊNCIAS"
    If TxtTipoGems = "3" Then Texto = Texto + "3-ENTRADAS DIVERSAS"
    If TxtTipoGems = "4" Then Texto = Texto + "4-SAÍDAS DIVERSAS"
    If TxtTipoGems = "5" Then Texto = Texto + "5-INVERTÁRIO"
    If TxtTipoGems = "6" Then Texto = Texto + "6-DEVOLUÇÕES"
    If TxtTipoGems = "7" Then Texto = Texto + "7-SAÍDAS VENDAS"
    If TxtTipoGems = "8" Then Texto = Texto + "8-DISTRIBUIÇÃO"
    LblNavegacao(0).Caption = Texto
    LblNavegacao(1).Caption = "TOTAL  :   R$ " + TxtValorTotal
End Sub
Private Sub PosicionarGrid()
    '****************************************************************************************************************************
    '********************************************* PRODUTO **********************************************************************
    '****************************************************************************************************************************
    CmdProduto(3).Visible = False
    PosL = 400
    ScrollProduto.Min = 0
    ScrollProduto.Value = 0
    ScrollProduto.Max = 0
    If Opcao <> "R" Then
        For A = 0 To 22
            TxtGridProduto(A).Alignment = DBGridProduto.Columns(A).Alignment
            TxtGridProduto(A).Top = 0
            TxtGridProduto(A).Left = PosL
            TxtGridProduto(A).Width = DBGridProduto.Columns(A).Width
            ScrollProduto.Max = ScrollProduto.Max + DBGridProduto.Columns(A).Width
            PosL = PosL + DBGridProduto.Columns(A).Width
        Next A
    Else
        TxtGridProduto(1).Locked = True              ' Nome
        TxtGridProduto(2).Locked = True              ' Unidade
        TxtGridProduto(3).Locked = True              ' Embalagem
        TxtGridProduto(4).Locked = True              ' Qtd
        TxtGridProduto(5).Locked = True              ' Total
        TxtGridProduto(6).Visible = False            ' Icms
        TxtGridProduto(7).Visible = False            ' Frete
        TxtGridProduto(8).Visible = False            ' Desp.Aces
        TxtGridProduto(9).Visible = False            ' DescontoRat
        TxtGridProduto(10).Visible = False           ' DescontoPer
        TxtGridProduto(11).Visible = False           ' Desconto
        TxtGridProduto(12).Visible = False           ' Ipi
        TxtGridProduto(13).Visible = False           ' BaseIpi
        TxtGridProduto(14).Visible = False           ' BaseIcm
        TxtGridProduto(15).Visible = False           ' Reducao
        TxtGridProduto(16).Visible = False           ' Cfop
        TxtGridProduto(17).Visible = False           ' Cst
        TxtGridProduto(18).Visible = False           ' BaseSt
        TxtGridProduto(19).Visible = False           ' ValorsT
        TxtGridProduto(20).Visible = False           ' BaseIcmsSt
        TxtGridProduto(21).Visible = False           ' ValorIcmsSt
        TxtGridProduto(22).Visible = False           ' Custo
        
        DBGridProduto.Columns(6).Visible = False     ' Icms
        DBGridProduto.Columns(7).Visible = False     ' Frete
        DBGridProduto.Columns(8).Visible = False     ' Desp.Aces
        DBGridProduto.Columns(9).Visible = False     ' Desconto
        DBGridProduto.Columns(10).Visible = False    ' DescontoRat
        DBGridProduto.Columns(11).Visible = False    ' DescontoPer
        DBGridProduto.Columns(12).Visible = False    ' Ipi
        DBGridProduto.Columns(13).Visible = False    ' BaseIpi
        DBGridProduto.Columns(14).Visible = False    ' BaseIcm
        DBGridProduto.Columns(15).Visible = False    ' Reducao
        DBGridProduto.Columns(16).Visible = False    ' Cfop
        DBGridProduto.Columns(17).Visible = False    ' Cst
        DBGridProduto.Columns(18).Visible = False    ' BaseSt
        DBGridProduto.Columns(19).Visible = False    ' ValorsT
        DBGridProduto.Columns(20).Visible = False    ' BaseIcmsSt
        DBGridProduto.Columns(21).Visible = False    ' ValorIcmsSt
        DBGridProduto.Columns(22).Visible = True     ' Custo
        For A = 0 To 22
            If TxtGridProduto(A).Visible = True Then
                TxtGridProduto(A).Alignment = DBGridProduto.Columns(A).Alignment
                TxtGridProduto(A).Top = 0
                TxtGridProduto(A).Left = PosL
                TxtGridProduto(A).Width = DBGridProduto.Columns(A).Width
                ScrollProduto.Max = ScrollProduto.Max + DBGridProduto.Columns(A).Width
                PosL = PosL + DBGridProduto.Columns(A).Width
            End If
        Next A
    End If
    '****************************************************************************************************************************
    FraProdutoPrincipal.Caption = ""
    FraProduto.Caption = ""
    FraProdutoBase.Caption = ""
    FraProdutoNavega.Caption = ""
    FraProdutoDados.Caption = ""
    FraProdutoBase.BorderStyle = 0
    FraProdutoNavega.BorderStyle = 0
    FraProdutoDados.BorderStyle = 0
    FraProdutoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridProduto.Left = 100
    DBGridProduto.Top = 50
    DBGridProduto.Height = 1420
    DBGridProduto.Width = ScrollProduto.Max + 500
    '****************************************************************************************************************************
    FraProduto.Left = 100
    FraProduto.Top = 150
    FraProduto.Height = 2800
    FraProduto.Width = DBGridProduto.Width
    '****************************************************************************************************************************
    FraProdutoBase.Left = 500
    FraProdutoBase.Top = 120
    FraProdutoBase.Height = 2100
    FraProdutoBase.Width = DBGridProduto.Width
    '****************************************************************************************************************************
    FraProdutoNavega.Left = 0
    FraProdutoNavega.Top = 0
    FraProdutoNavega.Height = 1500
    FraProdutoNavega.Width = DBGridProduto.Width + 100
    '****************************************************************************************************************************
    FraProdutoDados.Left = 0
    FraProdutoDados.Top = 1500
    FraProdutoDados.Height = 800
    FraProdutoDados.Width = DBGridProduto.Width + 100
    '****************************************************************************************************************************
    FraProdutoBotao.Left = 1000
    FraProdutoBotao.Top = 2300
    FraProdutoBotao.Height = 400
    FraProdutoBotao.Width = 1600
    '****************************************************************************************************************************
    CmdProdutoFirst.Left = 100
    CmdProdutoFirst.Top = 500
    CmdProdutoFirst.Height = 300
    CmdProdutoFirst.Width = 300
    '****************************************************************************************************************************
    CmdProdutoPrevious.Left = 100
    CmdProdutoPrevious.Top = 800
    CmdProdutoPrevious.Height = 300
    CmdProdutoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdProdutoNext.Left = 100
    CmdProdutoNext.Top = 1100
    CmdProdutoNext.Height = 300
    CmdProdutoNext.Width = 300
    '****************************************************************************************************************************
    CmdProdutoLast.Left = 100
    CmdProdutoLast.Top = 1400
    CmdProdutoLast.Height = 300
    CmdProdutoLast.Width = 300
    '****************************************************************************************************************************
    CmdProdutoIpi(0).Top = 310
    CmdProdutoIpi(1).Top = 310
    CmdProdutoIpi(2).Top = 310
    CmdProdutoIpi(0).Left = TxtGridProduto(13).Left + 200
    CmdProdutoIpi(1).Left = TxtGridProduto(13).Left + 200 + CmdProdutoIpi(0).Width * 1
    CmdProdutoIpi(2).Left = TxtGridProduto(13).Left + 200 + CmdProdutoIpi(0).Width * 2
    '****************************************************************************************************************************
    '********************************************* APLICACAO ********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollAplicacao.Min = 0
    ScrollAplicacao.Value = 0
    ScrollAplicacao.Max = 0
    For A = 0 To 6
        TxtGridAplicacao(A).Alignment = DBGridAplicacao.Columns(A).Alignment
        TxtGridAplicacao(A).Top = 0
        TxtGridAplicacao(A).Left = PosL
        TxtGridAplicacao(A).Width = DBGridAplicacao.Columns(A).Width
        ScrollAplicacao.Max = ScrollAplicacao.Max + DBGridAplicacao.Columns(A).Width
        PosL = PosL + DBGridAplicacao.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraAplicacaoPrincipal.Caption = ""
    FraAplicacao.Caption = ""
    FraAplicacaoBase.Caption = ""
    FraAplicacaoNavega.Caption = ""
    FraAplicacaoDados.Caption = ""
    FraAplicacaoBase.BorderStyle = 0
    FraAplicacaoNavega.BorderStyle = 0
    FraAplicacaoDados.BorderStyle = 0
    FraAplicacaoBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridAplicacao.Left = 100
    DBGridAplicacao.Top = 50
    DBGridAplicacao.Height = 1420
    DBGridAplicacao.Width = DBGridAplicacao.Width
    '****************************************************************************************************************************
    FraAplicacao.Left = 100
    FraAplicacao.Top = 150
    FraAplicacao.Height = 2800
    FraAplicacao.Width = 10300
    '****************************************************************************************************************************
    FraAplicacaoBase.Left = 500
    FraAplicacaoBase.Top = 120
    FraAplicacaoBase.Height = 2100
    FraAplicacaoBase.Width = 9600
    '****************************************************************************************************************************
    FraAplicacaoNavega.Left = 0
    FraAplicacaoNavega.Top = 0
    FraAplicacaoNavega.Height = 1500
    FraAplicacaoNavega.Width = DBGridAplicacao.Width + 100
    '****************************************************************************************************************************
    FraAplicacaoDados.Left = 0
    FraAplicacaoDados.Top = 1500
    FraAplicacaoDados.Height = 500
    FraAplicacaoDados.Width = DBGridAplicacao.Width + 100
    '****************************************************************************************************************************
    FraAplicacaoBotao.Left = 1000
    FraAplicacaoBotao.Top = 2300
    FraAplicacaoBotao.Height = 400
    FraAplicacaoBotao.Width = 950
    '****************************************************************************************************************************
    CmdAplicacaoFirst.Left = 100
    CmdAplicacaoFirst.Top = 500
    CmdAplicacaoFirst.Height = 300
    CmdAplicacaoFirst.Width = 300
    '****************************************************************************************************************************
    CmdAplicacaoPrevious.Left = 100
    CmdAplicacaoPrevious.Top = 800
    CmdAplicacaoPrevious.Height = 300
    CmdAplicacaoPrevious.Width = 300
    '****************************************************************************************************************************
    CmdAplicacaoNext.Left = 100
    CmdAplicacaoNext.Top = 1100
    CmdAplicacaoNext.Height = 300
    CmdAplicacaoNext.Width = 300
    '****************************************************************************************************************************
    CmdAplicacaoLast.Left = 100
    CmdAplicacaoLast.Top = 1400
    CmdAplicacaoLast.Height = 300
    CmdAplicacaoLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* PAGAR ************************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollPagar.Min = 0
    ScrollPagar.Value = 0
    ScrollPagar.Max = 0
    For A = 0 To 6
        TxtGridPagar(A).Alignment = DBGridPagar.Columns(A).Alignment
        TxtGridPagar(A).Top = 0
        TxtGridPagar(A).Left = PosL
        TxtGridPagar(A).Width = DBGridPagar.Columns(A).Width
        ScrollPagar.Max = ScrollPagar.Max + DBGridPagar.Columns(A).Width
        PosL = PosL + DBGridPagar.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraPagarPrincipal.Caption = ""
    FraPagar.Caption = ""
    FraPagarBase.Caption = ""
    FraPagarNavega.Caption = ""
    FraPagarDados.Caption = ""
    FraPagarBase.BorderStyle = 0
    FraPagarNavega.BorderStyle = 0
    FraPagarDados.BorderStyle = 0
    FraPagarBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridPagar.Left = 100
    DBGridPagar.Top = 50
    DBGridPagar.Height = 1420
    DBGridPagar.Width = DBGridPagar.Width
    '****************************************************************************************************************************
    FraPagar.Left = 100
    FraPagar.Top = 150
    FraPagar.Height = 2800
    FraPagar.Width = 10300
    '****************************************************************************************************************************
    FraPagarBase.Left = 500
    FraPagarBase.Top = 120
    FraPagarBase.Height = 2100
    FraPagarBase.Width = 9600
    '****************************************************************************************************************************
    FraPagarNavega.Left = 0
    FraPagarNavega.Top = 0
    FraPagarNavega.Height = 1500
    FraPagarNavega.Width = DBGridPagar.Width + 100
    '****************************************************************************************************************************
    FraPagarDados.Left = 0
    FraPagarDados.Top = 1500
    FraPagarDados.Height = 500
    FraPagarDados.Width = DBGridPagar.Width + 100
    '****************************************************************************************************************************
    FraPagarBotao.Left = 1000
    FraPagarBotao.Top = 2300
    FraPagarBotao.Height = 400
    FraPagarBotao.Width = 950
    '****************************************************************************************************************************
    CmdPagarFirst.Left = 100
    CmdPagarFirst.Top = 500
    CmdPagarFirst.Height = 300
    CmdPagarFirst.Width = 300
    '****************************************************************************************************************************
    CmdPagarPrevious.Left = 100
    CmdPagarPrevious.Top = 800
    CmdPagarPrevious.Height = 300
    CmdPagarPrevious.Width = 300
    '****************************************************************************************************************************
    CmdPagarNext.Left = 100
    CmdPagarNext.Top = 1100
    CmdPagarNext.Height = 300
    CmdPagarNext.Width = 300
    '****************************************************************************************************************************
    CmdPagarLast.Left = 100
    CmdPagarLast.Top = 1400
    CmdPagarLast.Height = 300
    CmdPagarLast.Width = 300
    '****************************************************************************************************************************
    '********************************************* FISCAIS **********************************************************************
    '****************************************************************************************************************************
    PosL = 400
    ScrollFiscais.Min = 0
    ScrollFiscais.Value = 0
    ScrollFiscais.Max = 0
    For A = 0 To 11
        TxtGridFiscais(A).Alignment = DBGridFiscais.Columns(A).Alignment
        TxtGridFiscais(A).Top = 0
        TxtGridFiscais(A).Left = PosL
        TxtGridFiscais(A).Width = DBGridFiscais.Columns(A).Width
        ScrollFiscais.Max = ScrollFiscais.Max + DBGridFiscais.Columns(A).Width
        PosL = PosL + DBGridFiscais.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraFiscaisPrincipal.Caption = ""
    FraFiscais.Caption = ""
    FraFiscaisBase.Caption = ""
    FraFiscaisNavega.Caption = ""
    FraFiscaisDados.Caption = ""
    FraFiscaisBase.BorderStyle = 0
    FraFiscaisNavega.BorderStyle = 0
    FraFiscaisDados.BorderStyle = 0
    FraFiscaisBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridFiscais.Left = 100
    DBGridFiscais.Top = 50
    DBGridFiscais.Height = 1420
    DBGridFiscais.Width = DBGridFiscais.Width
    '****************************************************************************************************************************
    FraFiscais.Left = 100
    FraFiscais.Top = 150
    FraFiscais.Height = 2800
    FraFiscais.Width = 10300
    '****************************************************************************************************************************
    FraFiscaisBase.Left = 500
    FraFiscaisBase.Top = 120
    FraFiscaisBase.Height = 2100
    FraFiscaisBase.Width = 9600
    '****************************************************************************************************************************
    FraFiscaisNavega.Left = 0
    FraFiscaisNavega.Top = 0
    FraFiscaisNavega.Height = 1500
    FraFiscaisNavega.Width = DBGridFiscais.Width + 100
    '****************************************************************************************************************************
    FraFiscaisDados.Left = 0
    FraFiscaisDados.Top = 1500
    FraFiscaisDados.Height = 500
    FraFiscaisDados.Width = DBGridFiscais.Width + 100
    '****************************************************************************************************************************
    FraFiscaisBotao.Left = 1000
    FraFiscaisBotao.Top = 2300
    FraFiscaisBotao.Height = 400
    FraFiscaisBotao.Width = 950
    '****************************************************************************************************************************
    CmdFiscaisFirst.Left = 100
    CmdFiscaisFirst.Top = 500
    CmdFiscaisFirst.Height = 300
    CmdFiscaisFirst.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisPrevious.Left = 100
    CmdFiscaisPrevious.Top = 800
    CmdFiscaisPrevious.Height = 300
    CmdFiscaisPrevious.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisNext.Left = 100
    CmdFiscaisNext.Top = 1100
    CmdFiscaisNext.Height = 300
    CmdFiscaisNext.Width = 300
    '****************************************************************************************************************************
    CmdFiscaisLast.Left = 100
    CmdFiscaisLast.Top = 1400
    CmdFiscaisLast.Height = 300
    CmdFiscaisLast.Width = 300
End Sub
Private Sub ScrollProduto_Change()
    FraProdutoNavega.Left = -ScrollProduto.Value
    FraProdutoDados.Left = -ScrollProduto.Value
End Sub
Private Sub ScrollAplicacao_Change()
    FraAplicacaoNavega.Left = -ScrollAplicacao.Value
    FraAplicacaoDados.Left = -ScrollAplicacao.Value
End Sub
Private Sub ScrollPagar_Change()
    FraPagarNavega.Left = -ScrollPagar.Value
    FraPagarDados.Left = -ScrollPagar.Value
End Sub
Private Sub ScrollFiscais_Change()
    FraFiscaisNavega.Left = -ScrollFiscais.Value
    FraFiscaisDados.Left = -ScrollFiscais.Value
End Sub
'*********************************************************************************************************************************
'************************************************** PRODUTO **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdProduto_GotFocus(Index As Integer)
    ScrollProduto.Value = 0
    FraProdutoNavega.Left = 0
End Sub
Private Sub CmdProduto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdProduto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        TxtIcmsStProd.SetFocus
    End If
    If KeyAscii = 13 Then CmdProduto(Index).SetFocus
End Sub
Private Sub CmdProduto_Click(Index As Integer)
    If ColunaProdutoSel = "" Then ColunaProdutoSel = "Produto"
    If TxtTipoMovimento = "" Then
        TabNavegacao.Tab = 1
        TxtTipoMovimento.SetFocus
        Exit Sub
    End If
    If Fisco = False And Index = 0 And TxtGridProduto(0) <> "" Then
        '************************************************************************************************************************
        '***************************************** ANALISE DE PEDIDOS 47 CEASA NÃO ENTRA ****************************************
        '************************************************************************************************************************
        If Not ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtEmpresa = "47") Then
            If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
                If BloqCompra = True And Trim(TxtPedido) <> "" Then
                    SQL = " SELECT Codigo FROM CadProduto " + Chr(13)
                    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtGridProduto(Index))
                    SQL = SQL + " AND   NaoComercializavel IS NOT NULL"
                    Set TblConsNaoComer = AbreTabela.SqlSELECT(SQL)
                    If TblConsNaoComer.EOF Then
                        Set TblConsNaoComer = Nothing
                        If TxtEmpresa <> "48" Then
                            SQL = " SELECT SUM(I.Quantidade * P.CompraFator) AS Quantidade,SUM(Total) AS Total" + Chr(13)
                            SQL = SQL + " FROM SicPedItem I,CadProduto P" + Chr(13)
                            SQL = SQL + " WHERE I.Produto = P.Codigo" + Chr(13)
                            SQL = SQL + " AND   I.Empresa = " + MSqlStr(TxtEmpresa) + Chr(13)
                            SQL = SQL + " AND   I.Registro IN ('" + Replace(TxtPedido, "/", "','") + "')" + Chr(13)
                            SQL = SQL + " AND   I.Produto = " + MSqlStr(TxtGridProduto(Index)) + Chr(13)
                        Else
                            SQL = " SELECT SUM(Saldo) AS Quantidade,SUM(Total) AS Total" + Chr(13)
                            SQL = SQL + " FROM CrossDockCadPedRes " + Chr(13)
                            SQL = SQL + " WHERE Registro IN ('" + Replace(TxtPedido, "/", "','") + "')" + Chr(13)
                            SQL = SQL + " AND   Produto = " + MSqlStr(TxtGridProduto(Index))
                        End If
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        QtdPedido = MVal(TblCons("Quantidade"))
                        VlrPedido = MVal(TblCons("Total"))
                        Set TblCons = Nothing
                        '********************************************************************************************************
                        VrDescProdInd = 0
                        If TxtDescontoItem = "X" Then
                            SQL = " SELECT Count(*) AS QtdItem, Sum(Total) AS Total, Sum(Desconto) AS TotalDesconto  " + Chr(13)
                            SQL = SQL + " FROM " + Chr(13)
                            SQL = SQL + " EstGemsItemTmp" + Chr(13)
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            Items = MVal(TblCons("QtdItem"))
                            Total = MVal(TblCons("Total")) + MVal(TxtGridProduto(5))
                            TotalDesconto = MVal(TblCons("TotalDesconto")) + MVal(TxtGridProduto(11))
                            Set TblCons = Nothing
                            PerRat = TotalDesconto / Total * 100
                            VrDescProdInd = MFormat(MVal(TxtGridProduto(5)) * PerRat / 100, "99999999#,##")
                            '********************************************************************************************************
                        End If
                        '********************************************************************************************************
                        QtdGems = (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4)))
                        CusGems = (MVal(TxtGridProduto(5)) + MVal(TxtGridProduto(7)) + MVal(TxtGridProduto(8)) - VrDescProdInd - MVal(TxtGridProduto(11)) + MVal(TxtGridProduto(12))) / (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4)))
                        '********************************************************************************************************
                        If QtdGems > QtdPedido Or MVal(QtdPedido) = 0 Then
                            Me.Hide
                            MsgBox "QUANTIDADE SUPERIOR A QUANTIDADE DO PEDIDO DE " + CStr(QtdPedido) + " UNIDADES", vbExclamation, "Atenção  ! ! !"
                            Me.Show: DoEvents
                            If TxtEmpresa = "48" Then
                                TxtGridProduto(3).SetFocus
                                Exit Sub
                            End If
                        End If
                        If MVal(QtdPedido) = 0 Then
                            TxtGridProduto(3).SetFocus
                            Exit Sub
                        End If
                        '********************************************************************************************************
                        If CusGems > (VlrPedido / QtdPedido) * 1.03 Then
                            Me.Hide
                            MsgBox "CUSTO SUPERIOR A 3% DO CUSTO DO PEDIDO DE R$ " + Trim(MFormat((VlrPedido / QtdPedido), "9999.99#,####")) + Chr(13) + Chr(13) + "        CUSTO DESTE ITEM NESTA GEMS R$ " + Trim(MFormat(CusGems, "9999.99#,####")), vbExclamation, "Atenção  ! ! !"
                            Me.Show: DoEvents
                            If TxtEmpresa = "48" Then
                                TxtGridProduto(3).SetFocus
                                Exit Sub
                            End If
                        End If
                    End If
                    Set TblConsNaoComer = Nothing
                End If
            End If
        End If
    End If
    '****************************************************************************************************************************
    If Index = 5 Then
        If TxtGridProduto(0) = "" Then
            MsgBox "Selecione um Produto Cabeça", vbExclamation, "Atenção ! ! !"
            TxtGridProduto(0).SetFocus
            Exit Sub
        End If
        If MVal(TxtGridProduto(3)) = 0 Then
            MsgBox "Informe a Quantidade do Produto Cabeça ", vbExclamation, "Atenção ! ! !"
            TxtGridProduto(3).SetFocus
            Exit Sub
        End If
        AjustarSubItem = True
        Transfer = "GEMS: " + TxtRegistro + "@" + TxtGridProduto(0) + " " + TxtGridProduto(1) + "  QTD:" + TxtGridProduto(3) + " " + TxtGridProduto(2) + "   VLR:" + TxtGridProduto(5)
        Me.Hide
        Set Foco = TxtGridProduto(5)
        FrmDisplayFormula.Show
        Exit Sub
    End If
    If Index = 4 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Decreto||' '||CadProduto.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " CadProduto.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Embalagem AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Quantidade AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Icms AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.SegFrete AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.DespAces AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.DescontoRat AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.DescontoPer AS " + DBGridProduto.Columns(10).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Desconto AS " + DBGridProduto.Columns(11).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Ipi AS " + DBGridProduto.Columns(12).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.BaseIpi AS " + DBGridProduto.Columns(13).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.BaseIcms AS " + DBGridProduto.Columns(14).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Reducao AS " + DBGridProduto.Columns(15).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Cfop AS " + DBGridProduto.Columns(16).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Cst AS " + DBGridProduto.Columns(17).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.BaseSt AS " + DBGridProduto.Columns(18).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.ValorsT AS " + DBGridProduto.Columns(19).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.BaseIcmsSt AS " + DBGridProduto.Columns(20).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.ValorIcmsSt AS " + DBGridProduto.Columns(21).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Custo AS " + DBGridProduto.Columns(22).DataField + "  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp, " + Chr(13)
        SQL = SQL + " CadProduto " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Produto = CadProduto.Codigo " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaProdutoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaProdutoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            ColClass = Replace(ColClass, "||", "")
            ColClass = Replace(ColClass, "'", "")
            SQL = SQL + " ORDER BY " + ColClass + ",EstGemsItemTmp.Produto"
        Else
            SQL = SQL + " ORDER BY EstGemsItemTmp.Produto"
        End If
        '************************************************************************************************************************
        On Error Resume Next
        TblGridEstGemsItem.Close
        On Error GoTo 0
        TblGridEstGemsItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridProduto.DataSource = TblGridEstGemsItem
        If Not (TblGridEstGemsItem.EOF) Then TblGridEstGemsItem.MoveLast
        '************************************************************************************************************************
        Exit Sub
    End If
    If Index = 0 And MVal(TxtGridProduto(0)) <> 0 And MVal(TxtGridProduto(4)) = 0 And TxtTipoGems <> "5" Then
        Msg = MsgBox("Este item é apenas complementar de preço  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbNo Then
            TxtGridProduto(4).SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error Resume Next
    If MVal(TxtGridProduto(22)) = 0 Then TxtGridProduto(22) = MVal(TxtGridProduto(5)) / MVal(TxtGridProduto(4)) / MVal(TxtGridProduto(3))
    On Error GoTo 0
    '****************************************************************************************************************************
    If Index = 2 Then
        For A = 0 To 22
            TxtGridProduto(A) = ""
        Next A
        TxtGridProduto(12).ToolTipText = ""
        '****************************************************************************************************************
        TxtFiscaisCalcular = "X"
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " EstGemsItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " " + Chr(13)
        SQL = SQL + " FROM  EstGemsItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        While Not (TblCons.EOF)
            If TxtFiscaisCalcular = "X" And TxtEmpresa <= "50" And (TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6") And TxtCfop <> "0000" Then
                '****************************************************************************************************************
                ChaveDecreto = Vinculo_Departamento(TblCons("Produto"), TxtDocumentoData, Right(LblDocumentoEmitenteDescricao, 2), TxtCfop)
                '****************************************************************************************************************
                SQL = " SELECT * FROM LivDepartamento " + Chr(13)
                SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto) + Chr(13)
                Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsDecreto.EOF) Then
                    Aliquota = TblConsDecreto("IcmsAliquota")
                    BaseCalc = TblConsDecreto("IcmsBase")
                    '************************************************************************************************************
                    '***************************** SEM BASE REDUZIDA ************************************************************
                    '************************************************************************************************************
                    If TipoFornecedor = "97" Then
                        Aliquota = 0
                        BaseCalc = 0
                    End If
                    '************************************************************************************************************
                    '***************************** MICRO EMPRESA ****************************************************************
                    '************************************************************************************************************
                    If TipoFornecedor = "98" Or CreditoIcms = "" Then
                        Aliquota = "0"
                        BaseCalc = 0
                    End If
                    '************************************************************************************************************
                    AliquotaIpi = VerificarIpiTipi(TblCons("Produto"))
                    SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
                    SQL = SQL + " Icms = " + AspTip + MStr(Aliquota) + AspTip + ",": MascTip = "##": MascCpo = TblConsDecreto("IcmsAliquota"): Mascara: Aliquota = MascRet + Chr(13)
                    SQL = SQL + " BaseIcms = (Total + Despaces - Desconto) *  " + AspTip + MStr(BaseCalc / 100) + AspTip + "," + Chr(13)
                    SQL = SQL + " Reducao = " + AspTip + MStr(100 - MVal(BaseCalc)) + AspTip + "," + Chr(13)
                    SQL = SQL + " Decreto = " + MSqlStr(Left(ChaveDecreto, 4)) + "," + Chr(13)
                    If AliquotaIpi <> 0 Then
                       SQL = SQL + " BaseIpi = Ipi / " + MSqlNum(AliquotaIpi / 100) + Chr(13)
                    Else
                       SQL = SQL + " BaseIpi = DECODE(Ipi,0,Total,BaseIpi)" + Chr(13)
                    End If
                    SQL = SQL + " WHERE Produto =  " + MSqlStr(TblCons("Produto"))
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
            TblCons.MoveNext
        Wend
        DoEvents
        Set TblCons = Nothing
        DisplayProduto
        Screen.MousePointer = 0
        If TabNavegacao.Tab = 2 Then
            TxtGridProduto(0).SetFocus
            DoEvents
        End If
        Exit Sub
    End If
    If Index = 3 Then
        ProdDesc = DBGridProduto.Columns(0)
        SQL = "UPDATE EstGemsItemTmp SET "
        SQL = SQL + " DescontoRat = " + AspTip + TxtGridProduto(9) + AspTip
        SQL = SQL + " WHERE "
        SQL = SQL + " Produto = " + AspTip + ProdDesc + AspTip
        AbreTabela.SqlSELECT (SQL)
        DisplayProduto
        Screen.MousePointer = 0
        Exit Sub
    End If
    If TxtGridProduto(0) = "" Then
        TxtGridProduto(0).SetFocus
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    If Opcao = "A" Then
        PosItem = TxtGridProduto(0)
    End If
    SQL = "DELETE EstGemsItemTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Produto = " + AspTip + TxtGridProduto(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO EstGemsItemTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Produto," + Chr(13)
        SQL = SQL + "Embalagem," + Chr(13)
        SQL = SQL + "Quantidade," + Chr(13)
        SQL = SQL + "Total," + Chr(13)
        SQL = SQL + "Icms," + Chr(13)
        SQL = SQL + "SegFrete," + Chr(13)
        SQL = SQL + "DespAces," + Chr(13)
        SQL = SQL + "DescontoRat," + Chr(13)
        SQL = SQL + "DescontoPer," + Chr(13)
        SQL = SQL + "Desconto," + Chr(13)
        SQL = SQL + "Ipi," + Chr(13)
        SQL = SQL + "BaseIpi," + Chr(13)
        SQL = SQL + "BaseIcms," + Chr(13)
        SQL = SQL + "Reducao," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Cst," + Chr(13)
        SQL = SQL + "BaseSt," + Chr(13)
        SQL = SQL + "ValorSt," + Chr(13)
        SQL = SQL + "BaseIcmsSt," + Chr(13)
        SQL = SQL + "ValorIcmsSt," + Chr(13)
        SQL = SQL + "Custo," + Chr(13)
        SQL = SQL + "Sequencia," + Chr(13)
        SQL = SQL + "Decreto" + Chr(13)
        SQL = SQL + ")" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                                    'Registro
        SQL = SQL + MSqlStr(TxtGridProduto(0)) + "," + Chr(13)                              'Produto
        SQL = SQL + MSqlNum(TxtGridProduto(3)) + "," + Chr(13)                              'Embalagem
        SQL = SQL + MSqlNum(TxtGridProduto(4)) + "," + Chr(13)                              'Quantidade
        SQL = SQL + MSqlNum(TxtGridProduto(5)) + "," + Chr(13)                              'Total
        SQL = SQL + MSqlNum(TxtGridProduto(6)) + "," + Chr(13)                              'Icms
        SQL = SQL + MSqlNum(TxtGridProduto(7)) + "," + Chr(13)                              'SegFrete
        SQL = SQL + MSqlNum(TxtGridProduto(8)) + "," + Chr(13)                              'DespAces
        SQL = SQL + MSqlStr(TxtGridProduto(9)) + "," + Chr(13)                              'DescontoRat
        SQL = SQL + MSqlNum(TxtGridProduto(10)) + "," + Chr(13)                             'DescontoPer
        SQL = SQL + MSqlNum(TxtGridProduto(11)) + "," + Chr(13)                             'Desconto
        SQL = SQL + MSqlNum(TxtGridProduto(12)) + "," + Chr(13)                             'Ipi
        SQL = SQL + MSqlNum(TxtGridProduto(13)) + "," + Chr(13)                             'BaseIpi
        SQL = SQL + MSqlNum(TxtGridProduto(14)) + "," + Chr(13)                             'BaseIcms
        SQL = SQL + MSqlNum(TxtGridProduto(15)) + "," + Chr(13)                             'Reducao
        SQL = SQL + MSqlStr(TxtGridProduto(16)) + "," + Chr(13)                             'Cfop
        SQL = SQL + MSqlStr(TxtGridProduto(17)) + "," + Chr(13)                             'Cst
        SQL = SQL + MSqlNum(TxtGridProduto(18)) + "," + Chr(13)                             'BaseSt
        SQL = SQL + MSqlNum(TxtGridProduto(19)) + "," + Chr(13)                             'ValorSt
        SQL = SQL + MSqlNum(TxtGridProduto(20)) + "," + Chr(13)                             'BaseIcmsSt
        SQL = SQL + MSqlNum(TxtGridProduto(21)) + "," + Chr(13)                             'ValorIcmsSt
        SQL = SQL + MSqlNum(TxtGridProduto(22)) + "," + Chr(13)                             'Custo
        SQL = SQL + MSqlStr(TxtGridProdutoSeq) + "," + Chr(13)                              'Sequencia
        SQL = SQL + MSqlStr(Left(TxtGridProduto(1), 4)) + ")"                               'Decreto
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        'PLANILHA DE APROVEITAMENTO
        '************************************************************************************************************************
        SQL = " SELECT Produto FROM CadProdutoApr WHERE Produto = " + AspTip + TxtGridProduto(0) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            SQL = " SELECT * FROM CadProdutoAprItem WHERE Produto = " + AspTip + TxtGridProduto(0) + AspTip + " ORDER BY Codigo"
            Set TblConsItem = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsItem.EOF) Then
                TblConsItem.MoveFirst
                While Not (TblConsItem.EOF)
                    Percentual = TblConsItem("Percentual") / 100
                    SQL = "INSERT INTO EstGemsItemTmp (" + Chr(13)
                    SQL = SQL + "Registro," + Chr(13)
                    SQL = SQL + "Produto," + Chr(13)
                    SQL = SQL + "Embalagem," + Chr(13)
                    SQL = SQL + "Quantidade," + Chr(13)
                    SQL = SQL + "Total," + Chr(13)
                    SQL = SQL + "Icms," + Chr(13)
                    SQL = SQL + "SegFrete," + Chr(13)
                    SQL = SQL + "DespAces," + Chr(13)
                    SQL = SQL + "DescontoRat," + Chr(13)
                    SQL = SQL + "DescontoPer," + Chr(13)
                    SQL = SQL + "Desconto," + Chr(13)
                    SQL = SQL + "Ipi," + Chr(13)
                    SQL = SQL + "BaseIpi," + Chr(13)
                    SQL = SQL + "BaseIcms," + Chr(13)
                    SQL = SQL + "Reducao," + Chr(13)
                    SQL = SQL + "Cfop," + Chr(13)
                    SQL = SQL + "Cst," + Chr(13)
                    SQL = SQL + "BaseSt," + Chr(13)
                    SQL = SQL + "ValorSt," + Chr(13)
                    SQL = SQL + "BaseIcmsSt," + Chr(13)
                    SQL = SQL + "ValorIcmsSt," + Chr(13)
                    SQL = SQL + "Custo," + Chr(13)
                    SQL = SQL + "Sequencia," + Chr(13)
                    SQL = SQL + "Decreto" + Chr(13)
                    SQL = SQL + ")" + Chr(13)
                    SQL = SQL + "Values (" + Chr(13)
                    SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                                    'Registro
                    SQL = SQL + MSqlStr(TxtGridProduto(0)) + "," + Chr(13)                              'Produto
                    SQL = SQL + MSqlNum(TxtGridProduto(3)) + "," + Chr(13)                              'Embalagem
                    SQL = SQL + MSqlNum(TxtGridProduto(4)) + "," + Chr(13)                              'Quantidade
                    SQL = SQL + MSqlNum(TxtGridProduto(5)) + "," + Chr(13)                              'Total
                    SQL = SQL + MSqlNum(TxtGridProduto(6)) + "," + Chr(13)                              'Icms
                    SQL = SQL + MSqlNum(TxtGridProduto(7)) + "," + Chr(13)                              'SegFrete
                    SQL = SQL + MSqlNum(TxtGridProduto(8)) + "," + Chr(13)                              'DespAces
                    SQL = SQL + MSqlStr(TxtGridProduto(9)) + "," + Chr(13)                              'DescontoRat
                    SQL = SQL + MSqlNum(TxtGridProduto(10)) + "," + Chr(13)                             'DescontoPer
                    SQL = SQL + MSqlNum(TxtGridProduto(11)) + "," + Chr(13)                             'Desconto
                    SQL = SQL + MSqlNum(TxtGridProduto(12)) + "," + Chr(13)                             'Ipi
                    SQL = SQL + MSqlNum(TxtGridProduto(13)) + "," + Chr(13)                             'BaseIpi
                    SQL = SQL + MSqlNum(TxtGridProduto(14)) + "," + Chr(13)                             'BaseIcms
                    SQL = SQL + MSqlNum(TxtGridProduto(15)) + "," + Chr(13)                             'Reducao
                    SQL = SQL + MSqlStr(TxtGridProduto(16)) + "," + Chr(13)                             'Cfop
                    SQL = SQL + MSqlStr(TxtGridProduto(17)) + "," + Chr(13)                             'Cst
                    SQL = SQL + MSqlNum(TxtGridProduto(18)) + "," + Chr(13)                             'BaseSt
                    SQL = SQL + MSqlNum(TxtGridProduto(19)) + "," + Chr(13)                             'ValorSt
                    SQL = SQL + MSqlNum(TxtGridProduto(20)) + "," + Chr(13)                             'BaseIcmsSt
                    SQL = SQL + MSqlNum(TxtGridProduto(21)) + "," + Chr(13)                             'ValorIcmsSt
                    SQL = SQL + MSqlNum(TxtGridProduto(22)) + "," + Chr(13)                             'Custo
                    SQL = SQL + MSqlStr(TxtGridProdutoSeq) + "," + Chr(13)                              'Sequencia
                    SQL = SQL + MSqlStr(Left(TxtGridProduto(1), 4)) + ")"                               'Decreto
                    AbreTabela.SqlSELECT (SQL)
                    TblConsItem.MoveNext
                Wend
            End If
            Set TblConsItem = Nothing
            SQL = "DELETE EstGemsItemTmp " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Produto = " + AspTip + TxtGridProduto(0) + AspTip
            AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
        TxtGridProdutoSeq = ""
    End If
    If TxtDescontoItem = "X" And Opcao = "I" Then
        SQL = "UPDATE EstGemsItemTmp SET "
        SQL = SQL + " DescontoRat = " + MSqlStr("X")
        SQL = SQL + " WHERE "
        SQL = SQL + " DescontoRat <> " + AspTip + "I" + AspTip
        SQL = SQL + " OR  "
        SQL = SQL + " DescontoRat IS NULL"
        AbreTabela.SqlSELECT (SQL)
        CalcularRateio
    End If
    DisplayProduto
1000
    '****************************************************************************************************************************
    TxtContabilCalcular = "X"
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub DisplayProduto()
    '****************************************************************************************************************************
    If CalculoAutomatico = True Then Exit Sub
    '****************************************************************************************************************************
    SQL = "SELECT Produto FROM EstGemsItemTmp GROUP BY Produto HAVING COUNT(*) >1"
    If PSqlCount(SQL) > 0 Then
        SQL = " SELECT "
        SQL = SQL + " Produto,"
        SQL = SQL + " SUM(Quantidade) AS Quantidade,"
        SQL = SQL + " Sum(Total) AS Total,"
        SQL = SQL + " SUM(Ipi) AS Ipi,"
        SQL = SQL + " SUM(SegFrete) AS SegFrete,"
        SQL = SQL + " SUM(Desconto) AS Desconto,"
        SQL = SQL + " SUM(BaseIpi) AS BaseIpi,"
        SQL = SQL + " SUM(BaseIcms) AS BaseIcms,"
        SQL = SQL + " SUM(DespAces) AS DespAces,"
        SQL = SQL + " SUM(PisBase) AS PisBase,"
        SQL = SQL + " SUM(Pis) AS Pis,"
        SQL = SQL + " SUM(CofinsBase) AS CofinsBase,"
        SQL = SQL + " SUM(Cofins) AS Cofins"
        SQL = SQL + " FROM EstGemsItemTmp GROUP BY Registro,Produto"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
                SQL = SQL + " Quantidade = " + MSqlNum(TblCons("Quantidade")) + ","
                SQL = SQL + " Total = " + MSqlNum(TblCons("Total")) + ","
                SQL = SQL + " Ipi = " + MSqlNum(TblCons("Ipi")) + ","
                SQL = SQL + " SegFrete = " + MSqlNum(TblCons("SegFrete")) + ","
                SQL = SQL + " BaseIpi = " + MSqlNum(TblCons("BaseIpi")) + ","
                SQL = SQL + " BaseIcms = " + MSqlNum(TblCons("BaseIcms")) + ","
                SQL = SQL + " DespAces = " + MSqlNum(TblCons("DespAces")) + ","
                SQL = SQL + " PisBase = " + MSqlNum(TblCons("PisBase")) + ","
                SQL = SQL + " Pis = " + MSqlNum(TblCons("Pis")) + ","
                SQL = SQL + " CofinsBase = " + MSqlNum(TblCons("CofinsBase")) + ","
                SQL = SQL + " Cofins = " + MSqlNum(TblCons("Cofins")) + " "
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto"))
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                SQL = "SELECT MAX(Rowid) AS Id  FROM EstGemsItemTmp" + Chr(13)
                SQL = SQL + " WHERE Produto = " + MSqlStr(TblCons("Produto"))
                Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                SQL = "DELETE EstGemsItemTmp " + Chr(13)
                SQL = SQL + " WHERE Produto = " + MSqlStr(TblCons("Produto")) + Chr(13)
                SQL = SQL + " AND   ROWID <> " + MSqlStr(TblConsMax("Id"))
                AbreTabela.SqlSELECT (SQL)
                 '****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Sequencia) FROM EstGemsItemTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MaxSeq = MVal(TblCons(0)) + 1
    Set TblCons = Nothing
    '****************************************************************************************************************************
1000
    SQL = "DROP SEQUENCE " + "T" + UsuarioCodigo + "_RODA_SEQ"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE SEQUENCE " + "T" + UsuarioCodigo + "_RODA_SEQ INCREMENT BY 1 START WITH " + CStr(MaxSeq) + " CACHE 1000"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    If SequenceExiste("T" + UsuarioCodigo + "_RODA_SEQ") = False Then GoTo 1000
    '****************************************************************************************************************************
    SQL = "UPDATE EstGemsItemTmp SET  Sequencia = TRIM(TO_CHAR(" + "T" + UsuarioCodigo + "_RODA_SEQ.NEXTVAL , '000000')) WHERE Sequencia IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Decreto||' '||CadProduto.Nome AS " + DBGridProduto.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " CadProduto.Unidade AS " + DBGridProduto.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Embalagem AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Quantidade AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Icms AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.SegFrete AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Despaces AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.DescontoRat AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.DescontOper AS " + DBGridProduto.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Desconto AS " + DBGridProduto.Columns(11).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Ipi AS " + DBGridProduto.Columns(12).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseIpi AS " + DBGridProduto.Columns(13).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseIcms AS " + DBGridProduto.Columns(14).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Reducao AS " + DBGridProduto.Columns(15).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Cfop AS " + DBGridProduto.Columns(16).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Cst AS " + DBGridProduto.Columns(17).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseSt AS " + DBGridProduto.Columns(18).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.ValorSt AS " + DBGridProduto.Columns(19).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseIcmsSt AS " + DBGridProduto.Columns(20).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.ValorIcmsSt AS " + DBGridProduto.Columns(21).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Custo AS " + DBGridProduto.Columns(22).DataField + "  " + Chr(13)
    SQL = SQL + " FROM  EstGemsItemTmp,CadProduto " + Chr(13)
    SQL = SQL + " WHERE EstGemsItemTmp.Produto = CadProduto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY EstGemsItemTmp.Sequencia, EstGemsItemTmp.Produto " + Chr(13)
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridEstGemsItem.Close
    TblGridEstGemsItem.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridProduto.DataSource = TblGridEstGemsItem
    If Not (TblGridEstGemsItem.EOF) Then TblGridEstGemsItem.MoveLast
    '****************************************************************************************************************************
    For A = 0 To 22
        TxtGridProduto(A) = ""
    Next A
    TxtGridProduto(12).ToolTipText = ""
    TxtGridProdutoSeq = ""
    '****************************************************************************************************************************
    CalculoTotal = True
    CalcularTotal
End Sub
Private Sub DisplayAplicacao()
    If CalculoAutomatico = True Then Exit Sub
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp.CCusto AS " + DBGridAplicacao.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia AS " + DBGridAplicacao.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp.TipoMovimento AS " + DBGridAplicacao.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " CadTipoMovimento.Nome AS " + DBGridAplicacao.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp.Fator AS " + DBGridAplicacao.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp.Percentual AS " + DBGridAplicacao.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp.Valor AS " + DBGridAplicacao.Columns(6).DataField + "  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp, " + Chr(13)
    SQL = SQL + " CadCCusto, CadTipoMovimento " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " EstGemsAplicacaoTmp.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY EstGemsAplicacaoTmp.CCusto, EstGemsAplicacaoTmp.TipoMovimento "
    '****************************************************************************************************************************
    TblGridEstGemsAplicacao.Close
    TblGridEstGemsAplicacao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridAplicacao.DataSource = TblGridEstGemsAplicacao
    If Not (TblGridEstGemsAplicacao.EOF) Then TblGridEstGemsAplicacao.MoveLast
    '****************************************************************************************************************************
    For A = 0 To 6
        TxtGridAplicacao(A) = ""
    Next A
End Sub
Private Sub DisplayPagar()
    If CalculoAutomatico = True Then Exit Sub
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " EstGemsPagarTmp.Ordem AS " + DBGridPagar.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsPagarTmp.Vencimento AS " + DBGridPagar.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsPagarTmp.Programacao AS " + DBGridPagar.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsPagarTmp.Valor AS " + DBGridPagar.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsPagarTmp.DescontoData AS " + DBGridPagar.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsPagarTmp.DescontoValor AS " + DBGridPagar.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsPagarTmp.Empresa AS " + DBGridPagar.Columns(6).DataField + "  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsPagarTmp  " + Chr(13)
    SQL = SQL + " ORDER BY EstGemsPagarTmp.Ordem "
    '****************************************************************************************************************************
    TblGridEstGemsPagar.Close
    TblGridEstGemsPagar.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridPagar.DataSource = TblGridEstGemsPagar
    If Not (TblGridEstGemsPagar.EOF) Then TblGridEstGemsPagar.MoveLast
    '****************************************************************************************************************************
    For A = 0 To 6
        TxtGridPagar(A) = ""
    Next A
End Sub
Private Sub DisplayFiscais()
    If CalculoAutomatico = True Then Exit Sub
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.TipoMovimento AS " + DBGridFiscais.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.Cfop AS " + DBGridFiscais.Columns(1).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.Aliquota AS " + DBGridFiscais.Columns(2).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.Decreto AS " + DBGridFiscais.Columns(3).DataField + " ," + Chr(13)
    '****************************************************************************************************************************
    If MVal(TxtPautaFiscal) <> 0 And MVal(TxtBaseIcms) <> 0 Then
        Pauta = MVal(TxtPautaFiscal) - MVal(TxtBaseIcms)
    Else
        Pauta = 0
    End If
    '****************************************************************************************************************************
    SQL = SQL + AspTip + MStr(-Pauta) + AspTip + " +"
    SQL = SQL + " EstGemsFiscaisTmp.IcmsBase AS " + DBGridFiscais.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.IcmsSt AS " + DBGridFiscais.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.IcmsIsento AS " + DBGridFiscais.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.IcmsOutras AS " + DBGridFiscais.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.IpiBase AS " + DBGridFiscais.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.IpiIsento AS " + DBGridFiscais.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.IpiOutras AS " + DBGridFiscais.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp.IpiCredito AS " + DBGridFiscais.Columns(11).DataField + ", " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + AspTip + MStr(-Pauta) + AspTip + " +"
    SQL = SQL + " EstGemsFiscaisTmp.IcmsBase + "
    SQL = SQL + " EstGemsFiscaisTmp.IcmsSt + "
    SQL = SQL + " EstGemsFiscaisTmp.IcmsIsento + "
    SQL = SQL + " EstGemsFiscaisTmp.IcmsOutras + "
    SQL = SQL + " EstGemsFiscaisTmp.IpiCredito"
    SQL = SQL + " AS " + DBGridFiscais.Columns(12).DataField + " " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsFiscaisTmp  " + Chr(13)
    SQL = SQL + " ORDER BY EstGemsFiscaisTmp.Aliquota , EstGemsFiscaisTmp.Decreto"
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridEstGemsFiscais.Close
    TblGridEstGemsFiscais.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridFiscais.DataSource = TblGridEstGemsFiscais
    TblGridEstGemsFiscais.MoveLast
    On Error GoTo 0
    '****************************************************************************************************************************
    For A = 0 To 11
        TxtGridFiscais(A) = ""
    Next A
End Sub
Private Sub CmdProdutoFirst_Click()
    If Not (TblGridEstGemsItem.EOF) Then TblGridEstGemsItem.MoveFirst
    CmdProdutoFirst.SetFocus
End Sub
Private Sub CmdProdutoPrevious_Click()
    On Error Resume Next
    If Not TblGridEstGemsItem.BOF Then TblGridEstGemsItem.MovePrevious
    If DBGridProduto.Row < 0 Then TblGridEstGemsItem.MoveFirst
    CmdProdutoPrevious.SetFocus
End Sub
Private Sub CmdProdutoNext_Click()
    If Not TblGridEstGemsItem.EOF Then TblGridEstGemsItem.MoveNext
    If DBGridProduto.Row < 0 Then TblGridEstGemsItem.MoveLast
    CmdProdutoNext.SetFocus
End Sub
Private Sub CmdProdutoLast_Click()
    If Not (TblGridEstGemsItem.EOF) Then TblGridEstGemsItem.MoveLast
    CmdProdutoLast.SetFocus
End Sub
Private Sub DBGridproduto_SelChange(Cancel As Integer)
    If DBGridProduto.SelStartCol >= 0 Then
        ColunaProdutoSel = DBGridProduto.Columns(DBGridProduto.SelStartCol).DataField
    Else
        ColunaProdutoSel = DBGridProduto.Columns(0).DataField
    End If
    CmdProduto(4).ToolTipText = "Classificar por " + ColunaProdutoSel
    On Error Resume Next
    For A = 0 To 22
        TxtGridProduto(A) = DBGridProduto.Columns(A)
    Next A
    TxtGridProduto(12).ToolTipText = ""
    SQL = "SELECT Sequencia FROM EstGemsItemTmp WHERE Registro = " + MSqlStr(TxtRegistro) + " AND Produto = " + AspTip + TxtGridProduto(0) + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    On Error Resume Next
    If Not (IsNull(TblCons(0))) Then TxtGridProdutoSeq = TblCons(0)
    Set TblCons = Nothing
    If TxtGridProduto(9) = "X" Then
        CmdProduto(3).ForeColor = &HC00000
        CmdProduto(3).ToolTipText = "Desmarcar Desconto"
    Else
        CmdProduto(3).ForeColor = &HFF&
        CmdProduto(3).ToolTipText = "Marcar Desconto"
    End If
End Sub
Private Sub TxtGridProduto_DblClick(Index As Integer)
    If Index = 9 Then
        If Trim(TxtGridProduto(Index)) = " " Then TxtGridProduto(Index) = "X": Exit Sub
        If TxtGridProduto(Index) = "X" Then TxtGridProduto(Index) = " ": Exit Sub
    End If
End Sub
Private Sub TxtGridProduto_GotFocus(Index As Integer)
    TabNavegacao.Tab = 2
    If Index = 0 Then
        If TxtGridProdutoSeq = "" Then
            SQL = "SELECT Count(*) FROM EstGemsItemTmp WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            MascTip = "######": MascCpo = TblCons(0) + 1: Mascara: TxtGridProdutoSeq = MascRet
            Set TblCons = Nothing
        End If
    End If
    If Index = 5 Then
        MascTip = "99999999#,##": MascCpo = TxtGridProduto(5): Mascara: TxtGridProduto(5) = MascRet
    End If
    If Index = 0 Then
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
            If ChkVinculo.Value = 0 Then
                MensStatusBar "[F1]-GridEan [F5]-GridNome"
                TxtGridProduto(0).ToolTipText = "[F1]-Grid Ean [F5]-Grid Nome"
            Else
                MensStatusBar "[F1]Ean [F4]Similar [F5]Nome"
                TxtGridProduto(0).ToolTipText = "[F1]-Grid Ean [F4]-Grid Similar [F5]-Grid Nome"
            End If
        Else
            If ChkVinculo.Value = 0 Then
                MensStatusBar "[F1]-GridNome"
                TxtGridProduto(0).ToolTipText = "[F1]-GridNome"
            Else
                MensStatusBar "[F1]Nome  [F4]Similar"
                TxtGridProduto(0).ToolTipText = "[F1]-Grid Nome   [F4]-Grid Similar"
            End If
        End If
    End If
    TxtGridProduto(Index).SelStart = 0
    TxtGridProduto(Index).SelLength = Len(TxtGridProduto(Index))
    TxtGridProduto(Index).BackColor = &H80000016
    If Index = 5 And TxtTipoGems = "5" Then
        LblProdutoInv.Visible = True
    Else
        LblProdutoInv.Visible = False
    End If
    If Index = 14 And MVal(TxtGridProduto(5)) <> 0 And MVal(TxtGridProduto(15)) <> 0 Then
        TxtGridProduto(14) = Int(((MVal(TxtGridProduto(5)) + MVal(TxtGridProduto(8)) - MVal(TxtGridProduto(11))) * (100 - MVal(TxtGridProduto(15))) / 100) * 100 + 0.5) / 100
        If MVal(TxtGridProduto(6)) = 0 Then                                                                                                           'Aliquota
            TxtGridProduto(14) = "0"                                                                                                                  'BaseIcms
        End If
    End If
    If Index = 14 And MVal(TxtGridProduto(5)) <> 0 And MVal(TxtGridProduto(15)) = 0 Then
       TxtGridProduto(14) = (MVal(TxtGridProduto(5)) + MVal(TxtGridProduto(8)) - MVal(TxtGridProduto(11)))                                            'BaseIcms=Total
       If MVal(TxtGridProduto(6)) = 0 Then                                                                                                            'Aliquota
       TxtGridProduto(14) = "0"                                                                                                                       'BaseIcms
    End If
    End If
    If Index = 15 Then
       MascTip = "99#,####": MascCpo = TxtGridProduto(15): Mascara: TxtGridProduto(15) = MascRet
    End If
    If Opcao <> "R" Then
       Scroll = 0
       For A = 0 To Index
           Scroll = Scroll + TxtGridProduto(A).Width
       Next A
       Scroll = Scroll - 8000
       If Scroll < 0 Then Scroll = 0
       ScrollProduto.Value = Scroll
       FraProdutoNavega.Left = -ScrollProduto.Value
    Else
       On Error GoTo 1000
       For A = 0 To 99999
           DBGridProduto.Row = A
           If DBGridProduto.Columns(15) = "" Then
               TxtGridProduto(0) = DBGridProduto.Columns(0)
               Exit Sub
           End If
       Next A
    End If
1000

    '********************************************************************************************************************************
    ComerOk = True
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProduto " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtGridProduto(0))
    SQL = SQL + " AND   NaoComercializavel IS NOT NULL"
    Set TblConsNaoComer = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsNaoComer.EOF) Then
        ComerOk = False
    End If
    Set TblConsNaoComer = Nothing
End Sub
Private Sub TxtGridProduto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF4 Or KeyCode = vbKeyF5 Or KeyCode = vbKeyF9 Then
            TxtGridProduto(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridProduto(Index)
            If ChkVinculo.Value = 0 Then
                If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
                        FrmGridCadProdutoEan.Show
                    End If
                    If KeyCode = vbKeyF5 Then
                        FrmGridCadProduto.Show
                    End If
                Else
                    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
                        FrmGridCadProduto.Show
                    End If
                End If
            Else
                If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
                        FrmGridCadProdutoEan.Show
                    End If
                    If KeyCode = vbKeyF4 Then
                        Transfer = TxtDocumentoEmitente
                        FrmGridCadProdutoSimilar.Show
                    End If
                    If KeyCode = vbKeyF5 Then
                        FrmGridCadProduto.Show
                    End If
                Else
                    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
                        FrmGridCadProduto.Show
                    End If
                    If KeyCode = vbKeyF4 Then
                        Transfer = TxtDocumentoEmitente
                        FrmGridCadProdutoSimilar.Show
                    End If
                End If
            End If
        End If
    End If
    If KeyCode = vbKeyUp Then
        If Index = 0 Then TabNavegacao.Tab = TabNavegacao.Tab - 1: TxtContabilCalcular.SetFocus: Exit Sub
    End If
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridProduto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 Then
            If TxtGridProduto(0) = "" Then TxtIcmsStProd.SetFocus: Exit Sub
        End If
        If TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
            If Index >= 5 Then
                If MVal(TxtGridProduto(3)) = 0 Or MVal(TxtGridProduto(4)) = 0 Or MVal(TxtGridProduto(5)) = 0 Then
                    TxtGridProduto(3).SetFocus
                Else
                    CmdProduto(0).SetFocus
                End If
                Exit Sub
            End If
        End If
        If Index = 12 Then
             If MVal(TxtGridProduto(12)) <> 0 And MVal(TxtGridProduto(13)) = 0 Then
                BaseIpi = MVal(TxtGridProduto(5)) + MVal(TxtGridProduto(7)) + MVal(TxtGridProduto(8))
                TxtGridProduto(12).ToolTipText = "BASE DE CALCULO IPI POR REGRA : " + MFormat(BaseIpi, "99999999999#,##")
                AliquotaIpi = VerificarIpiTipi(TxtGridProduto(0))
                If AliquotaIpi <> 0 Then
                   BaseIpi = MFormat(MVal(TxtGridProduto(12)) / (AliquotaIpi / 100), "99999999999#,##")
                Else
                   BaseIpi = 0
                End If
                TxtGridProduto(13) = MFormat(BaseIpi, "99999999999#,##")
             End If
        End If
        If Index = 13 Then
             AliquotaIpi = VerificarIpiTipi(TxtGridProduto(0))
             If AliquotaIpi <> 0 Then
                BaseIpi = MFormat(MVal(TxtGridProduto(12)) / (AliquotaIpi / 100), "99999999999#,##")
             Else
                BaseIpi = 0
             End If
             If MVal(BaseIpi) <> MVal(TxtGridProduto(13)) Then
                CmdProdutoIpi_Click (2)
                TxtGridProduto(14).SetFocus
                Exit Sub
             End If
        End If
        If Index >= 21 Then
            If TxtTipoGems <> "5" And (MVal(TxtGridProduto(3)) = 0 Or MVal(TxtGridProduto(4)) = 0 Or MVal(TxtGridProduto(5)) = 0) Then
                If TxtTipoGems <> "1" Then
                    TxtGridProduto(3).SetFocus
                    Exit Sub
                Else
                    CmdProduto(0).SetFocus
                    Exit Sub
                End If
            Else
                CmdProduto(0).SetFocus
                Exit Sub
            End If
        Else
            If Opcao <> "R" Then
                If Index = 0 Then
                    TxtGridProduto(3).SetFocus
                Else
                    Sendkeys "{TAB}"
                End If
            Else
                If TxtGridProduto(0) <> "" Then
                    TxtGridProduto(15).SetFocus
                Else
                    TxtIcmsStProd.SetFocus
                End If
            End If
        End If
        Exit Sub
    End If
    If Index = 0 And ChkVinculo.Value = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridProduto_LostFocus(Index As Integer)
    '****************************************************************************************************************************
    TxtGridProduto(Index).BackColor = &H80000018
    MensStatusBar ""
    '****************************************************************************************************************************
    If Index = 9 Then
        If Trim(TxtGridProduto(Index)) = "" Then TxtGridProduto(Index) = " ": Exit Sub
        If Not (TxtGridProduto(9) = " " Or TxtGridProduto(9) = "X" Or TxtGridProduto(9) = "I") Then
            TxtGridProduto(9).SetFocus
            Exit Sub
        End If
    End If
    If (Index = 3 Or Index = 4) And (TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "6" Or TxtTipoGems = "7" Or TxtTipoGems = "8") Then
        If MVal(TxtGridProduto(3)) <> 0 And MVal(TxtGridProduto(4)) <> 0 Then
            If MVal(TxtGridProduto(5)) = 0 Then
                If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                    If EmpresaBasica > "50" Then EmpBase = MFormat(EmpresaBasica - 50, "##") Else EmpBase = EmpresaBasica
                    If EmpBase = "48" Or EmpresaBasica = "49" Or EmpresaBasica = "50" Then
                        CustoFinal = VerificarCusto("CustoTransferencia", TxtGridProduto(0), "01", TxtData)
                    Else
                        CustoFinal = VerificarCusto("CustoTransferencia", TxtGridProduto(0), EmpBase, TxtData)
                    End If
                Else
                    SQL = " SELECT CustoFinal " + Chr(13)
                    SQL = SQL + " FROM CadProduto" + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    SQL = SQL + " Codigo = " + AspTip + TxtGridProduto(0) + AspTip + Chr(13)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If (TblCons.EOF) Then
                        CustoFinal = 0
                    Else
                        CustoFinal = TblCons("CustoFinal")
                    End If
                    Set TblCons = Nothing
                End If
                MascTip = "999999#,####": MascCpo = MVal(CustoFinal) * (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))): Mascara                    'Total
                TxtGridProduto(5) = MascRet
            End If
        End If
    End If
    '****************************************************************************************************************************
    If Len(TxtGridProduto(Index)) <> 0 Then
        MascTip = ""
        If Index = 0 Then MascTip = "#####-#"              'Produto
        If ChkVinculo.Value = 1 Then
            If Index = 0 Then MascTip = ""                 'Produto
        End If
        If Index = 3 Then MascTip = "99999999#"            'Embalagem
        If Index = 4 Then MascTip = "999999#,###"          'Quantidade
        If Index = 5 Then MascTip = "99999999#,##"         'Total
        If Index = 6 Then MascTip = "99#"                  'Icms
        If Index = 7 Then MascTip = "99999999#,##"         'SegFrete
        If Index = 8 Then MascTip = "99999999#,##"         'DespAces
        If Index = 9 Then MascTip = ""                     'DescontoRat
        If Index = 10 Then MascTip = "999#,###"            'DescontoPer
        If Index = 11 Then MascTip = "99999999#,##"        'Desconto
        If Index = 12 Then MascTip = "99999999#,##"        'Ipi
        If Index = 13 Then MascTip = "99999999#,##"        'BaseIpi
        If Index = 14 Then MascTip = "99999999#,##"        'BaseIcms
        If Index = 15 Then MascTip = "99#,####"            'Reducao
        If Index = 16 Then MascTip = "####"                'Cfop
        If Index = 17 Then MascTip = "###"                 'Cst
        If Index = 18 Then MascTip = "99999999#,##"        'BaseSt
        If Index = 19 Then MascTip = "99999999#,##"        'ValorSt
        If Index = 20 Then MascTip = "99999999#,##"        'BaseIcmsSt
        If Index = 21 Then MascTip = "99999999#,##"        'ValorIcmsSt
        If Index = 22 Then MascTip = "999999#,####"        'Custo
        If Index = 23 Then MascTip = "######"              'Sequencia
        '********************************************************************************************************************************
        If Index = 13 And InStr(TxtGridProduto(Index), "%") <> 0 Then
           TxtGridProduto(13) = MVal(TxtGridProduto(12)) / (MVal(ReplaceAll(TxtGridProduto(Index), "%", "")) / 100)
        End If
        '********************************************************************************************************************************
        If MascTip <> "" Then
            MascCpo = TxtGridProduto(Index): Mascara: TxtGridProduto(Index) = MascRet
        End If
        If Index = 3 And TxtTipoGems <> "5" Then
            If MVal(TxtGridProduto(3)) = 0 Then
                MsgBox "Embalagem invalida !!!", vbExclamation, "Atenção  ! ! !"
                TxtGridProduto(Index) = ""
                TxtGridProduto(Index).SetFocus
                Exit Sub
            End If
        End If
        If Index = 0 Then
            '********************************************************************************************************************************
            ComerOk = True
            '****************************************************************************************************************************
            SQL = " SELECT Codigo FROM CadProduto " + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtGridProduto(Index))
            SQL = SQL + " AND   NaoComercializavel IS NOT NULL"
            Set TblConsNaoComer = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsNaoComer.EOF) Then
                ComerOk = False
            End If
            Set TblConsNaoComer = Nothing
        End If
        '********************************************************************************************************************************
        If Fisco = False And Index = 0 Then
            '****************************************************************************************************************************
            '**************************************** ANALISE DE PEDIDOS ****************************************************************
            '****************************************************************************************************************************
            If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
                If BloqCompra = True And Trim(TxtPedido) <> "" Then
                    If ComerOk = True Then
                        SQL = " SELECT SUM(Quantidade) AS Quantidade,SUM(Total) AS Total" + Chr(13)
                        SQL = SQL + " FROM "
                        If TxtEmpresa <> "48" Then
                            SQL = SQL + " SicPedItem " + Chr(13)
                        Else
                            SQL = SQL + " CrossDockCadPedRes " + Chr(13)
                        End If
                        SQL = SQL + " WHERE Registro IN ('" + Replace(TxtPedido, "/", "','") + "')" + Chr(13)
                        SQL = SQL + " AND   Produto = " + MSqlStr(TxtGridProduto(Index))
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                        If MVal(TblCons("Quantidade")) = 0 Then
                            Set TblCons = Nothing
                            MsgBox "NÃO EXISTE O PRODUTO : " + TxtGridProduto(Index) + Chr(13) + Chr(13) + "NAS NUMERAÇÃO DOS PEDIDOS...", vbExclamation, "Atenção  ! ! !"
                            TxtGridProduto(Index).SetFocus
                            Exit Sub
                        End If
                        Set TblCons = Nothing
                    End If
                End If
            End If
        End If
        '****************************************************************************************************************************
        If Index = 0 Then ComplementoPreco = False
        '****************************************************************************************************************************
        If ComerOk = True Then
            If Index = 4 And TxtTipoGems <> "5" Then
                If (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))) = 0 Then
                    If TxtTipoGems = 1 Then
                        Msg = MsgBox("Este item é apenas complementar de preço  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
                        If Msg = vbYes Then
                            ComplementoPreco = True
                        Else
                            ComplementoPreco = False
                        End If
                        If ComplementoPreco = False Then
                            MsgBox "Quantidade invalida !!!", vbExclamation, "Atenção  ! ! !"
                            TxtGridProduto(4) = ""
                            TxtGridProduto(5) = ""
                            TxtGridProduto(Index).SetFocus
                            Exit Sub
                        End If
                    End If
                End If
            End If
            If (Index = 5 And TxtTipoGems <> "5") And ComplementoPreco = False Then
                If MVal(TxtGridProduto(3)) <> 0 And (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))) = 0 Then
                    MsgBox "Informe Quantidade !!!", vbExclamation, "Atenção  ! ! !"
                    TxtGridProduto(4) = ""
                    TxtGridProduto(5) = ""
                    TxtGridProduto(4).SetFocus
                    TxtGridProduto(4).SelStart = 0
                    TxtGridProduto(4).SelLength = Len(TxtGridProduto(3))
                    TxtGridProduto(4).BackColor = &H80000016
                    Exit Sub
                End If
                If (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
                    If (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))) <> 0 Then
                        Unitario = MVal(TxtGridProduto(5)) / (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4)))
                    End If
                    UnitarioMin = MVal(CustoFinal) * 1
                    UnitarioMax = MVal(CustoFinal) * 1
                    If Int(Unitario * 10000 + 0.5) < Int(UnitarioMin * 10000 + 0.5) Or Int(Unitario * 10000 + 0.5) > Int(UnitarioMax * 10000 + 0.5) Then
                        MascTip = "999999#,#####": MascCpo = Unitario: Mascara: Unitario = "R$ " + Trim(MascRet)
                        MascTip = "999999#,#####": MascCpo = UnitarioMin: Mascara: UnitarioMin = "R$ " + Trim(MascRet)
                        MascTip = "999999#,#####": MascCpo = UnitarioMax: Mascara: UnitarioMax = "R$ " + Trim(MascRet)
                        MascTip = "999999#,#####": MascCpo = MVal(CustoFinal): Mascara: UnitarioCusto = "R$ " + Trim(MascRet)
                        MascTip = "999999#,#####": MascCpo = MVal(CustoFinal) * (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))): Mascara: TotalCusto = "R$ " + Trim(MascRet)
                        Ms = "   Verifique Custo Unitario - " + Unitario + Chr(13) + Chr(13)
                        Ms = Ms + "           Provavelmente Invalido !!!" + Chr(13) + Chr(13)
                        Ms = Ms + "Em nosso sistema-Unit:" + UnitarioCusto + "   Total:" + TotalCusto
                        MsgBox UCase(Ms), vbExclamation, "Atenção  ! ! !"
                    End If
                End If
            End If
            If Index = 5 And TxtTipoGems <> "5" And ComplementoPreco = False Then
                If MVal(TxtGridProduto(5)) = 0 Then
                    MsgBox "Unitário invalido !!!", vbExclamation, "Atenção  ! ! !"
                    TxtGridProduto(5) = ""
                    TxtGridProduto(4).SetFocus
                    TxtGridProduto(4).SelStart = 0
                    TxtGridProduto(4).SelLength = Len(TxtGridProduto(4))
                    TxtGridProduto(4).BackColor = &H80000016
                    Exit Sub
                End If
            End If
            If Index = 6 Then
                If MVal(TxtGridProduto(Index)) > 25 Then
                    MsgBox "Percentual Inválido", vbExclamation, "Atenção  ! ! !"
                    TxtGridProduto(Index).SetFocus
                    Exit Sub
                End If
            End If
            If Index = 10 And MVal(TxtGridProduto(10)) <> MVal(DBGridProduto.Columns(10)) Then
                TxtGridProduto(11) = "0,00"
            End If
            If Index = 10 And MVal(TxtGridProduto(11)) = 0 Then
                If MVal(TxtGridProduto(Index)) <> 0 Then
                    MascTip = "99999999#,##": MascCpo = MVal(TxtGridProduto(5)) * MVal(TxtGridProduto(10)) / 100: Mascara: TxtGridProduto(11) = MascRet
                End If
            End If
            If Index = 11 And MVal(TxtGridProduto(11)) <> 0 Then
                MascTip = "999#,###": MascCpo = MVal(TxtGridProduto(11)) / MVal(TxtGridProduto(5)) * 100: Mascara: TxtGridProduto(10) = MascRet
            End If
            If Index = 11 Then
                If MVal(TxtGridProduto(Index)) > (MVal(TxtGridProduto(3)) * MVal(TxtGridProduto(4))) * MVal(TxtGridProduto(5)) * 0.5 Then
                    MsgBox "Valor da desconto superior a 50%", vbExclamation, "Atenção  ! ! !"
                End If
            End If
            If Index = 12 Then
                 If (MVal(TxtGridProduto(12)) <> 0 And MVal(TxtGridProduto(13)) = 0) Then
                    AliquotaIpi = VerificarIpiTipi(TxtGridProduto(0))
                    If AliquotaIpi <> 0 Then
                       BaseIpi = MVal(TxtGridProduto(12)) / (AliquotaIpi / 100)
                    Else
                       BaseIpi = 0
                    End If
                End If
            End If
            If Index = 13 Then
                If (MVal(TxtGridProduto(12)) <> 0 And MVal(TxtGridProduto(13)) = 0) Then
                    MsgBox UCase(TxtGridProduto(13).ToolTipText), vbExclamation, "ATENÇÃO !!!"
                    TxtGridProduto(13) = TxtGridProduto(5)
                   Exit Sub
                End If
            End If
            If Index = 14 Then
                If MVal(TxtGridProduto(Index)) > MVal(TxtGridProduto(5)) Then
                    MsgBox "Valor da Base superior ao unitário", vbExclamation, "Atenção  ! ! !"
                End If
                If Int(MVal(TxtGridProduto(15))) = 61 Then TxtGridProduto(15) = "61.1110"
            End If
            If Index = 16 Then
                SQL = "SELECT * FROM LivCfop WHERE Codigo = " + MSqlStr(TxtGridProduto(16))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If (TblCons.EOF) Then
                    MsgBox "Cfop Não Cadastrado", vbExclamation, "Atenção  ! ! !"
                    TxtGridProduto(16).SetFocus
                    Exit Sub
                End If
            End If
            If Index = 17 Then
                SQL = "SELECT * FROM livstributaria WHERE Codigo = " + MSqlStr(TxtGridProduto(17))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If (TblCons.EOF) Then
                    MsgBox "CST Não Cadastrado", vbExclamation, "Atenção  ! ! !"
                    TxtGridProduto(17).SetFocus
                    Exit Sub
                End If
            End If
        End If
        If Index = 0 Then
            If Len(TxtGridProduto(0)) <> 0 Then
                If Len(TxtGridProduto(0)) = 8 Then
                    SQL = "SELECT Codigo FROM CadProduto WHERE Classificacao = " + AspTip + TxtGridProduto(0) + AspTip + " OR ClassificacaoOld = " + AspTip + TxtGridProduto(0) + AspTip
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If (TblCons.EOF) Then
                        '********************************************************************************************************
                        If ChkVinculo.Value = 1 Then
                            SQL = "SELECT Codigo FROM CadProdutoSimilar WHERE Similar = " + AspTip + Trim(TxtGridProduto(0)) + AspTip + " AND Fornecedor = " + AspTip + TxtDocumentoEmitente + AspTip
                            Set TblCons = AbreTabela.SqlSELECT(SQL)
                            If (TblCons.EOF) Then
                                MsgBox "Produto Não Cadastrado no Vinculo do Emitente" + Chr(13) + Chr(13) + "Tecle [F4] para consultar,Alterar ou Cadastrar", vbExclamation, "Atenção  ! ! !"
                                Set TblCons = Nothing
                                TxtGridProduto(0) = ""
                                TxtGridProduto(0).SetFocus
                                Exit Sub
                            Else
                                TxtGridProduto(0) = TblCons("Codigo")
                                Set TblCons = Nothing
                                TxtGridProduto(0).SetFocus
                                Exit Sub
                            End If
                        End If
                        '********************************************************************************************************
                        MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção  ! ! !"
                        Set TblCons = Nothing
                        TxtGridProduto(0) = ""
                        TxtGridProduto(0).SetFocus
                        Exit Sub
                    Else
                        TxtGridProduto(0) = TblCons("Codigo")
                        Set TblCons = Nothing
                    End If
                End If
            End If
            '********************************************************************************************************************
            If ChkVinculo.Value = 0 Then
                MascTip = "#####-#": MascCpo = TxtGridProduto(Index): Mascara: TxtGridProduto(Index) = MascRet
            End If
            SQL = "SELECT Nome, Capacidade, CompraFator, Unidade ,Ativo , Situacao, SituacaoFe, CustoFinal, CreditoIcms  FROM CadProduto WHERE Codigo = " + AspTip + TxtGridProduto(Index) + AspTip
            Set TblConsProd = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsProd.EOF) Then
                TxtGridProduto(1) = TblConsProd("Nome")
                TxtGridProduto(2) = TblConsProd("Unidade")
                If MVal(TxtGridProduto(16)) = 0 Then TxtGridProduto(16) = TxtCfop
                If MVal(TxtGridProduto(17)) = 0 Then TxtGridProduto(17) = TblConsProd("Situacao")
                CustoFinal = TblConsProd("CustoFinal")
                If TxtTipoGems = "1" And TblConsProd("Ativo") <> "X" Then
                    MsgBox TxtGridProduto(Index) + " " + TblConsProd("Nome") + Chr(13) + Chr(13) + "            PRODUTO DESATIVADO ...", vbExclamation, "Atenção  ! ! !"
                End If
                If TxtGridProduto(3) = "" Then
                    If TxtTipoGems = "2" Or TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
                        TxtGridProduto(3) = "1"
                    End If
                    If TxtGridProduto(3) = "" Then
                        If IsNull(TblConsProd("CompraFator")) Then
                            TxtGridProduto(3) = "1"
                        Else
                            If TblConsProd("CompraFator") = 0 Then
                                TxtGridProduto(3) = "1"
                            Else
                                TxtGridProduto(3) = TblConsProd("CompraFator")
                            End If
                        End If
                    End If
                End If
                If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
                    TxtGridProduto(1) = TblConsProd("Nome") + " " + MStr(TblConsProd("Capacidade"))
                    If TxtTipoGems = "1" Or TxtTipoGems = "6" Then
                        TxtGridProduto(2) = TblConsProd("Unidade")
                    Else
                        TxtGridProduto(2) = "UN"
                    End If
                End If
                '****************************************************************************************************************
                If TxtDocumentoData = "" Then TxtDocumentoData = TxtData
                If LblDocumentoEmitenteDescricao = "" Then LblDocumentoEmitenteDescricao = EmpresaUF
                '****************************************************************************************************************
                If (TxtTipoGems = "1" Or TxtTipoGems = "2" Or TxtTipoGems = "6") And TxtCfop <> "0000" Then
                        If Flag51 = True Then
                           ChaveDecreto = Vinculo_Departamento(TxtGridProduto(Index), TxtDocumentoData, Right(LblDocumentoEmitenteDescricao, 2), TxtCfop, False)
                        Else
                           ChaveDecreto = Vinculo_Departamento(TxtGridProduto(Index), TxtDocumentoData, Right(LblDocumentoEmitenteDescricao, 2), TxtCfop, True)
                        End If
                        '****************************************************************************************************************
                        Decreto = Left(ChaveDecreto, 4)
                        '****************************************************************************************************************
                        TxtGridProduto(1) = Decreto + " " + TxtGridProduto(1)
                        '****************************************************************************************************************
                        Situacao = TblConsProd("Situacao")
                        SituacaoFe = TblConsProd("SituacaoFe")
                        CreditoIcmsProd = MStr(TblConsProd("CreditoIcms"))
                        '****************************************************************************************************************
                        Set TblConsProd = Nothing
                        '****************************************************************************************************************
                        If ChaveDecreto = "" Then
                            TxtGridProduto(0).SetFocus
                            Exit Sub
                        End If
                        If CreditoIcmsProd = "X" And MVal(TxtCfop) <> 0 Then
                             '****************************************************************************************************************
                            SQL = " SELECT * FROM LivDepartamento " + Chr(13)
                            SQL = SQL + " WHERE Chave = " + AspTip + ChaveDecreto + AspTip
                            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                            If TblConsDecreto.EOF Then
                                MsgBox "Departamentos Fiscais/Decretos" + Chr(13) + Chr(13) + "        Não Cadastrado" + Chr(13) + Chr(13) + "CHAVE : " + ChaveDecreto, vbCritical, "Atenção !!!"
                                For A = 0 To 22
                                     TxtGridProduto(A) = ""
                                Next A
                                TxtGridProduto(12).ToolTipText = ""
                                TxtGridProduto(0).SetFocus
                                Exit Sub
                            End If
                            AnaSituacaoTr = TblConsDecreto("IcmsSituacao")
                            '****************************************************************************************************************
                            If (Left(TxtCfop, 1) = "1" Or Left(TxtCfop, 1) = "5") And AnaSituacaoTr = UCase("ST") Then
                                Chave = Decreto + "-" + Right(LblDocumentoEmitenteDescricao, 2) + "-" + CStr(CfopSt)
                                '****************************************************************************************************************
                                SQL = " SELECT * FROM LivDepartamento " + Chr(13)
                                SQL = SQL + " WHERE Chave = " + MSqlStr(Chave)
                                Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                                If TblConsDecreto.EOF Then
                                    MsgBox "Departamentos Fiscais/Decretos" + Chr(13) + Chr(13) + "        Não Cadastrado" + Chr(13) + Chr(13) + "CHAVE : " + Chave, vbCritical, "Atenção !!!"
                                    For A = 0 To 22
                                         TxtGridProduto(A) = ""
                                    Next A
                                    TxtGridProduto(12).ToolTipText = ""
                                    TxtGridProduto(0).SetFocus
                                    Exit Sub
                                End If
                                AnaSituacaoTr = TblConsDecreto("IcmsSituacao")
                                '****************************************************************************************************************
                            End If
                            BasedeCalculoIpi = TblConsDecreto("IpiBase")
                            TxtGridProduto(6) = TblConsDecreto("IcmsAliquota")
                            Set TblConsDecreto = Nothing
                        Else
                            TxtGridProduto(6) = "0"            'Aliquota icms
                            TxtGridProduto(14) = "0"           'Base Icms
                            TxtGridProduto(15) = "0,0000"      'ReduçãoIcms
                        End If
                        '************************************************************************************************************
                        '***************************** SEM BASE REDUZIDA ************************************************************
                        '************************************************************************************************************
                        If TipoFornecedor = "97" Then
                            TxtGridProduto(15) = "0,0000"
                        End If
                        '************************************************************************************************************
                        '***************************** MICRO EMPRESA ****************************************************************
                        '************************************************************************************************************
                        If TipoFornecedor = "98" Or CreditoIcms = "" Then
                            TxtGridProduto(6) = "0"
                            TxtGridProduto(15) = "0,0000"
                        End If
                        '************************************************************************************************************
                Else
                        TxtGridProduto(6) = "0"            'Aliquota icms
                        TxtGridProduto(14) = "0"           'Base Icms
                        TxtGridProduto(15) = "0,0000"      'ReduçãoIcms
                End If
                '********************************************************************************************************************
                '********************************************************************************************************************
                '********************************************************************************************************************
                If Index <> 0 Then
                    SQL = "SELECT "
                    SQL = SQL + " Registro,"
                    SQL = SQL + " Produto,"         ' 0-Produto
                    SQL = SQL + " Embalagem,"       ' 3-Embalagem
                    SQL = SQL + " Quantidade,"      ' 4-Quantidade
                    SQL = SQL + " Total,"           ' 5-Total
                    SQL = SQL + " Icms,"            ' 6-Icms
                    SQL = SQL + " SegFrete,"        ' 7-SegFrete
                    SQL = SQL + " DespAces,"        ' 8-DespAces
                    SQL = SQL + " DescontoRat,"     ' 9-DescontoRat
                    SQL = SQL + " DescontoPer,"     '10-DescontoPer
                    SQL = SQL + " Desconto,"        '11-Desconto
                    SQL = SQL + " Ipi,"             '12-Ipi
                    SQL = SQL + " BaseIpi,"         '13-BaseIpi
                    SQL = SQL + " BaseIcms,"        '14-BaseIcms
                    SQL = SQL + " Reducao,"         '15-Reducao
                    SQL = SQL + " Cst,"             '16-Cst
                    SQL = SQL + " Cfop,"            '17-Cfop
                    SQL = SQL + " BaseSt,"          '18-BaseSt
                    SQL = SQL + " ValorSt,"         '19-ValorSt
                    SQL = SQL + " BaseIcmsSt,"      '20-BaseIcmsSt
                    SQL = SQL + " ValorIcmsSt,"     '21-ValorIcmsSt
                    SQL = SQL + " Custo"            '22-Custo
                    SQL = SQL + " FROM EstGemsItemTmp WHERE Produto= " + AspTip + TxtGridProduto(Index) + AspTip
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If Not (TblCons.EOF) Then
                        For A = 3 To 22
                            If Not (IsNull(TblCons(A - 1))) Then
                                TxtGridProduto(A) = TblCons(A - 1)
                                MascTip = ""
                                If A = 3 Then MascTip = "99999999#"             'Embalagem
                                If A = 4 Then MascTip = "999999#,###"           'Quantidade
                                If A = 5 Then MascTip = "99999999#,##"          'Total
                                If A = 6 Then MascTip = "99#"                   'Icms
                                If A = 7 Then MascTip = "99999999#,##"          'SegFrete
                                If A = 8 Then MascTip = "99999999#,##"          'DespAces
                                If A = 9 Then MascTip = ""                      'DescontoRat
                                If A = 10 Then MascTip = "9999999#,###"         'DescontoPer
                                If A = 11 Then MascTip = "99999999#,##"         'Desconto
                                If A = 12 Then MascTip = "99999999#,##"         'Ipi
                                If A = 13 Then MascTip = "99999999#,##"         'BaseIpi
                                If A = 14 Then MascTip = "99999999#,##"         'BaseIcms
                                If A = 15 Then MascTip = "99#,####"             'Reducao
                                If A = 16 Then MascTip = "####"                 'Cfop
                                If A = 17 Then MascTip = "###"                  'Cst
                                If A = 18 Then MascTip = "99999999#,##"         'BaseSt
                                If A = 19 Then MascTip = "99999999#,##"         'ValorSt
                                If A = 20 Then MascTip = "99999999#,##"         'BaseIcmsSt
                                If A = 21 Then MascTip = "99999999#,##"         'ValorIcmsSt
                                If A = 22 Then MascTip = "999999#,####"         'Custo
                                If MascTip <> "" Then
                                        MascCpo = TxtGridProduto(A): Mascara: TxtGridProduto(A) = MascRet
                                End If
                            Else
                                TxtGridProduto(A) = ""
                            End If
                        Next A
                    End If
                End If
            Else
                '************************************************************************************************************
                If ChkVinculo.Value = 1 Then
                    SQL = "SELECT Codigo FROM CadProdutoSimilar WHERE Similar = " + AspTip + Trim(TxtGridProduto(0)) + AspTip + " AND Fornecedor = " + AspTip + TxtDocumentoEmitente + AspTip
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If (TblCons.EOF) Then
                        MsgBox "Produto Não Cadastrado no Vinculo do Emitente" + Chr(13) + Chr(13) + "Tecle [F4] para consultar,Alterar ou Cadastrar", vbExclamation, "Atenção  ! ! !"
                        Set TblCons = Nothing
                        TxtGridProduto(0).SetFocus
                        Exit Sub
                    Else
                        TxtGridProduto(0) = TblCons("Codigo")
                        Set TblCons = Nothing
                        TxtGridProduto(0).SetFocus
                        Exit Sub
                    End If
                End If
                '************************************************************************************************************
                TxtGridProduto(1) = ""
                TxtGridProduto(2) = ""
                MsgBox "Produto Não Cadastrado", vbExclamation, "Atenção  ! ! !"
                TxtGridProduto(0) = ""
                TxtGridProduto(0).SetFocus
                Set TblCons = Nothing
                Exit Sub
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub CmdProdutoIpi_Click(Index As Integer)
     If TxtGridProduto(0) = "" Then Exit Sub
     '*********************************************************************************************************************************
     If Index = 0 Then
        AliquotaIpi = VerificarIpiTipi(TxtGridProduto(0))
        If AliquotaIpi <> 0 Then
           BaseIpi = MVal(TxtGridProduto(12)) / (AliquotaIpi / 100)
        Else
           BaseIpi = 0
        End If
        TxtGridProduto(13) = MFormat(BaseIpi, "99999999#,##")
        TxtGridProduto(13).SetFocus
        Exit Sub
     End If
     '*********************************************************************************************************************************
     If Index = 1 Then
         SQL = " SELECT I.Codigo AS Tipi,I.Nome AS Descricao,I.Aliquota AS Aliquota,P.Codigo AS Codigo,P.Nome AS  FROM CadProdutoTipi I,CadProduto P" + Chr(13)
         SQL = SQL + " WHERE P.Dip = I.Codigo" + Chr(13)
         SQL = SQL + " AND P.Codigo = " + MSqlStr(TxtGridProduto(0))
         Set TblConsIpi = AbreTabela.SqlSELECT(SQL)
         '*********************************************************************************************************************************
         Ms = TblConsIpi("Codigo") + " " + TblConsIpi("Nome") + Chr(13) + Chr(13)
         Ms = Ms + "CÓDIGO DA TIPI EM NOSSO CADASTRO : " + TblConsIpi("Tipi") + Chr(13)
         Ms = Ms + MTexto(TblConsIpi("Descricao"), 120) + Chr(13) + Chr(13)
         Ms = Ms + "INFORME O CÓDIGO DA TIPI" + Chr(13)
         Ms = Ms + "(CLASSIFICAÇÃO FISCAL)" + Chr(13)
         Me.Hide
         Dip = UCase(InputBox(Ms, "ATENÇÃO !!! COMUNIQUE AO DEPARTAMENTO FISCAL", TblConsIpi("Tipi"), MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
         If Dip = "" Then
             Me.Show: DoEvents
             TxtGridProduto(0).SetFocus
             Set TblConsIpi = Nothing
             GoTo 1000
         Else
             SQL = " SELECT G1.Nome AS Grau01," + Chr(13)
             SQL = SQL + "  G2.Nome AS Grau02," + Chr(13)
             SQL = SQL + "  G3.Nome AS Grau03," + Chr(13)
             SQL = SQL + "  C1.Nome AS Nome  " + Chr(13)
             SQL = SQL + " FROM CadProdutoTipi C1," + Chr(13)
             SQL = SQL + " CadProdutoTipi G1," + Chr(13)
             SQL = SQL + " CadProdutoTipi G2," + Chr(13)
             SQL = SQL + " CadProdutoTipi G3" + Chr(13)
             SQL = SQL + " WHERE C1.Grau01 = G1.Codigo" + Chr(13)
             SQL = SQL + " AND   C1.Grau02 = G2.Codigo" + Chr(13)
             SQL = SQL + " AND   C1.Grau02 = G3.Codigo" + Chr(13)
             SQL = SQL + " AND   C1.Grau01 <> '00'" + Chr(13)
             SQL = SQL + " AND   C1.Codigo  = " + MSqlStr(Dip)
             Set TblCons = AbreTabela.SqlSELECT(SQL)
             If Not (TblCons.EOF) Then
                 MsgBox Left(Dip, 2) + "-" + TblCons("Grau01") + vbCrLf + Left(Dip, 4) + "-" + TblCons("Grau02") + vbCrLf + Left(Dip, 6) + "-" + TblCons("Grau03") + vbCrLf + Dip + "-" + TblCons("Nome"), vbApplicationModal, "CÓDIGO DA TIPI P/ A DIP :" + Dip + "    " + TblConsIpi("Codigo") + " " + TblConsIpi("Nome")
             Else
                 MsgBox "TIPI Não Cadastrado", vbExclamation, "Atenção  !!!"
                 Me.Show: DoEvents
                 Set TblConsIpi = Nothing
                 Set TblCons = Nothing
                 GoTo 1000
             End If
             Set TblCons = Nothing
             '*********************************************************************************************************************************
             SQL = " UPDATE CadProduto SET Dip = " + MSqlStr(Dip) + " WHERE Codigo = " + MSqlStr(TxtGridProduto(0))
             AbreTabela.SqlSELECT (SQL)
             Me.Show: DoEvents
             TxtGridProduto(13).SetFocus
             Set TblConsIpi = Nothing
             Exit Sub
         End If
    End If
    '*********************************************************************************************************************************
    If Index = 2 Then
        Me.Hide
        SQL = " SELECT I.Codigo AS Tipi,I.Nome AS Descricao,I.Aliquota AS Aliquota,P.Codigo AS Codigo,P.Nome AS  FROM CadProdutoTipi I,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE P.Dip = I.Codigo" + Chr(13)
        SQL = SQL + " AND P.Codigo = " + MSqlStr(TxtGridProduto(0))
        Set TblConsIpi = AbreTabela.SqlSELECT(SQL)
        Tam = Len(TblConsIpi("Descricao"))
        If Tam > 120 Then Tam = 120
        If Tam < 80 Then Tam = 80
        Ms = MCenterSt("VERIFIQUE SE NOSSO CADASTRO DE TIPI ESTA CORRETO", Tam) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("CODIGO DA TIPI VINCULADO : " + TblConsIpi("Tipi"), Tam) + Chr(13) + Chr(13)
        Ms = Ms + MTexto(TblConsIpi("Descricao"), Tam, "M") + Chr(13) + Chr(13)
        Ns = "IPI DIGITADO   : " + MFormat(MVal(TxtGridProduto(13)), "99999999#,##")
        If MVal(TxtGridProduto(13)) <> 0 Then
            Ns = Ns + MFormat(MVal(TxtGridProduto(12)) / MVal(TxtGridProduto(13)) * 100, "9999#,##") + "% "
        Else
            Ns = Ns + MFormat(0, "9999#,##") + "% "
        End If
        Ns = Ns + MFormat(MVal(TxtGridProduto(12)), "99999999#,##")
        Ms = Ms + MCenterSt(Ns, Tam + 15) + Chr(13) + Chr(13)
        If MVal(TblConsIpi("Aliquota")) <> 0 Then
            Ns = "IPI BASE TIPI  :" + MFormat(MVal(TxtGridProduto(12)) / (TblConsIpi("Aliquota") / 100), "99999999#,##")
        Else
            Ns = "IPI BASE TIPI  :" + MFormat(0, "99999999#,##")
        End If
        Ns = Ns + MFormat(TblConsIpi("Aliquota"), "9999#,##") + "% "
        Ns = Ns + MFormat(MVal(TxtGridProduto(12)), "99999999#,##")
        Ms = Ms + MCenterSt(Ns, Tam + 15) + Chr(13) + Chr(13)
        
        MsgBox Ms, vbApplicationModal, TblConsIpi("Codigo") + " " + TblConsIpi("Nome")
        Me.Show: DoEvents
        TxtGridProduto(13).SetFocus
        GoTo 1000
     End If

1000
    Me.Show: DoEvents
End Sub
'*********************************************************************************************************************************
'************************************************** APLICACAO ********************************************************************
'*********************************************************************************************************************************
Private Sub CmdAplicacao_GotFocus(Index As Integer)
    ScrollAplicacao.Value = 0
    FraAplicacaoNavega.Left = 0
End Sub
Private Sub CmdAplicacao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdAplicacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        TxtCCustoRat.SetFocus
    End If
    If KeyAscii = 13 Then CmdAplicacao(Index).SetFocus
End Sub
Private Sub CmdAplicacao_Click(Index As Integer)
    If TxtGridAplicacao(0) = "" Then
        TxtGridAplicacao(0).SetFocus
        Exit Sub
    End If
    If TxtGridAplicacao(2) = "" Then
        TxtGridAplicacao(2).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    If Index = 0 Then
        SQL = "SELECT * FROM EstGemsAplicacaoTmp " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " CCusto = " + AspTip + TxtGridAplicacao(0) + AspTip + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " TipoMovimento = " + AspTip + TxtGridAplicacao(2) + AspTip + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Ms = "Já existe um Lançamento para esta aplicação neste tipo de movimento " + Chr(13) + Chr(13) + "    Deseja substituir o valor por este digitado agora ????"
            Msg = MsgBox(Ms, vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                TxtGridAplicacao(4) = MVal(TxtGridAplicacao(4)) + MVal(TblCons("Fator"))
            End If
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsAplicacaoTmp " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CCusto = " + AspTip + TxtGridAplicacao(0) + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " TipoMovimento = " + AspTip + TxtGridAplicacao(2) + AspTip + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO EstGemsAplicacaoTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "CCusto," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Fator, " + Chr(13)
        SQL = SQL + "Percentual, " + Chr(13)
        SQL = SQL + "Valor)" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
        SQL = SQL + AspTip + TxtGridAplicacao(0) + AspTip + "," + Chr(13)
        MascTip = "###": MascCpo = TxtGridAplicacao(2): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "999999#.#####": MascCpo = TxtGridAplicacao(4): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "999999#.##": MascCpo = TxtGridAplicacao(5): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "999999#.###": MascCpo = TxtGridAplicacao(6): Mascara
        SQL = SQL + MSqlStr(MascRet) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    CalcularAplicacao
    DisplayAplicacao
End Sub
Private Sub CmdAplicacaoFirst_Click()
    If Not (TblGridEstGemsAplicacao.EOF) Then TblGridEstGemsAplicacao.MoveFirst
    CmdAplicacaoFirst.SetFocus
End Sub
Private Sub CmdAplicacaoPrevious_Click()
    On Error Resume Next
    If Not TblGridEstGemsAplicacao.BOF Then TblGridEstGemsAplicacao.MovePrevious
    If DBGridAplicacao.Row < 0 Then TblGridEstGemsAplicacao.MoveFirst
    CmdAplicacaoPrevious.SetFocus
End Sub
Private Sub CmdAplicacaoNext_Click()
    If Not TblGridEstGemsAplicacao.EOF Then TblGridEstGemsAplicacao.MoveNext
    If DBGridAplicacao.Row < 0 Then TblGridEstGemsAplicacao.MoveLast
    CmdAplicacaoNext.SetFocus
End Sub
Private Sub CmdAplicacaoLast_Click()
    If Not (TblGridEstGemsAplicacao.EOF) Then TblGridEstGemsAplicacao.MoveLast
    CmdAplicacaoLast.SetFocus
End Sub
Private Sub CalcularAplicacao()
    If Opcao = "V" Then Exit Sub
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    'If Not (TxtTipoGems = "1" Or TxtTipoGems = "4") Then Exit Sub
    If Not (TxtTipoGems = "1" Or TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "6") Then Exit Sub
    SQL = "SELECT Sum(Fator) AS FatorTotal FROM EstGemsAplicacaoTmp "
    SQL = SQL + "WHERE "
    SQL = SQL + "Registro = " + MSqlStr(TxtRegistro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If MVal(TblCons("FatorTotal")) = 0 Then
        Set TblCons = Nothing
        Exit Sub
    End If
    If Not (IsNull(TblCons("FatorTotal"))) Then
        MascTip = "999999999#.#####": MascCpo = MNull(TblCons("FatorTotal")): Mascara: FatorTotal = MascRet
        Set TblCons = Nothing
        MascTip = "999999999#.####": MascCpo = TxtValorContabil: Mascara
        ValorContabil = MascRet
        '************************************************************************************************************************
        SQL = "UPDATE EstGemsAplicacaoTmp SET "
        SQL = SQL + "Percentual = Fator / " + AspTip + FatorTotal + AspTip + " * 100 , "
        SQL = SQL + "Valor = Fator / " + AspTip + FatorTotal + AspTip + " * " + AspTip + ValorContabil + AspTip
        AbreTabela.SqlSELECT (SQL)
        On Error Resume Next
        On Error GoTo 0
    Else
        Set TblCons = Nothing
        Exit Sub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    DBGridAplicacao.Columns(4).Caption = "Fator:" + Trim(Replace(FatorTotal, ".", ","))
    DBGridAplicacao.Columns(5).Caption = "(%)100,000"
    DBGridAplicacao.Columns(6).Caption = "Vr:" + MascDecimais(MVal(TxtValorContabil), 13, 2, 2, False)
    '****************************************************************************************************************************
    If CalculoAutomatico = False Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp.CCusto AS " + DBGridAplicacao.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " CadCCusto.Nome||' '||CadCCusto.Referencia AS " + DBGridAplicacao.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp.TipoMovimento AS " + DBGridAplicacao.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " CadTipoMovimento.Nome AS " + DBGridAplicacao.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp.Fator AS " + DBGridAplicacao.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp.Percentual AS " + DBGridAplicacao.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp.Valor AS " + DBGridAplicacao.Columns(6).DataField + "  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp, " + Chr(13)
        SQL = SQL + " CadCCusto, CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp.CCusto = CadCCusto.Codigo " + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " EstGemsAplicacaoTmp.TipoMovimento = CadTipoMovimento.Codigo " + Chr(13)
        SQL = SQL + " ORDER BY EstGemsAplicacaoTmp.CCusto, EstGemsAplicacaoTmp.TipoMovimento "
        '************************************************************************************************************************
        TblGridEstGemsAplicacao.Close
        TblGridEstGemsAplicacao.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridAplicacao.DataSource = TblGridEstGemsAplicacao
        If Not (TblGridEstGemsAplicacao.EOF) Then TblGridEstGemsAplicacao.MoveLast
    End If
    '****************************************************************************************************************************
End Sub
Private Sub DBGridAplicacao_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 6
        TxtGridAplicacao(A) = DBGridAplicacao.Columns(A)
    Next A
End Sub
Private Sub TxtGridAplicacao_GotFocus(Index As Integer)
    TabNavegacao.Tab = 3
    If Index = 0 Then MensStatusBar "[F1]-Grid"
    If Index = 2 Then MensStatusBar "[F1]-Grid"
    If Index = 4 Then MensStatusBar "[F1]-Calcular"
    If Index = 4 Then MascTip = "9999999#,#####"       'Fator
    If Index = 5 Then MascTip = "99#,###"              'Percentual
    If Index = 6 Then MascTip = "99999999#,##"         'Valor
    If Index = 2 And TxtGridAplicacao(0) <> "" And TxtGridAplicacao(Index) = "" Then
        TxtGridAplicacao(Index) = TxtTipoMovimento
    End If
    If Index = 4 Or Index = 5 Or Index = 6 Then
        If TxtGridAplicacao(Index) = "" Then MascCpo = TxtGridAplicacao(Index): Mascara: TxtGridAplicacao(Index) = MascRet
    End If
    TxtGridAplicacao(Index).SelStart = 0
    TxtGridAplicacao(Index).SelLength = Len(TxtGridAplicacao(Index))
    TxtGridAplicacao(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridAplicacao(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 0 Then Scroll = 0
    ScrollAplicacao.Value = Scroll
    FraAplicacaoNavega.Left = -ScrollAplicacao.Value
End Sub
Private Sub TxtGridAplicacao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridAplicacao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridAplicacao(Index)
            FrmGridCadCCusto.Show
        End If
    End If
    If Index = 2 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridAplicacao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridAplicacao(Index)
            FrmGridCadTipoMovimento.Show
        End If
    End If
    If Index = 4 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridAplicacao(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridAplicacao(Index)
            Me.Hide
            FrmCalculadora.Show
            Exit Sub
        End If
    End If
    If KeyCode = vbKeyUp Then
        If Index = 0 Then TabNavegacao.Tab = TabNavegacao.Tab - 1: TxtGridProduto(0).SetFocus: Exit Sub
        Sendkeys "+{TAB}"
    End If
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridAplicacao_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridAplicacao(0) = "" Then
            If TxtGridPagar(0).Enabled = True Then
                TabNavegacao.Tab = 4
                TxtGridPagar(0).SetFocus
                Exit Sub
            Else
                Sendkeys "{TAB}"
                Exit Sub
            End If
        End If
        If Index = 0 Then TxtGridAplicacao(2).SetFocus: Exit Sub
        If Index = 2 Then TxtGridAplicacao(4).SetFocus: Exit Sub
        If Index = 4 Then CmdAplicacao(0).SetFocus: Exit Sub
        Sendkeys "{TAB}": Exit Sub
    End If
End Sub
Private Sub TxtGridAplicacao_LostFocus(Index As Integer)
    TxtGridAplicacao(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridAplicacao(0) = "" And FocoPoint = False Then
        On Error Resume Next
        TxtCCustoRat.SetFocus
        Exit Sub
    End If
    If Index = 4 And MVal(TxtGridAplicacao(2)) = 0 Then
        On Error Resume Next
        TxtGridAplicacao(2).SetFocus
        Exit Sub
    End If
    If Len(TxtGridAplicacao(Index)) <> 0 Then
        MascTip = ""
        If Index = 0 Then MascTip = "#####"                'CCusto
        If Index = 2 Then MascTip = "###"                  'TipoMovimento
        If Index = 4 Then MascTip = "9999999#,#####"       'Fator
        If Index = 5 Then MascTip = "99#,###"              'Percentual
        If Index = 6 Then MascTip = "99999999#,##"         'Valor
        If MascTip <> "" Then
            If Index = 0 Then
                If Len(TxtGridAplicacao(Index)) < 5 Then
                    MascCpo = TxtGridAplicacao(Index): Mascara: TxtGridAplicacao(Index) = MascRet
                End If
            Else
                MascCpo = TxtGridAplicacao(Index): Mascara: TxtGridAplicacao(Index) = MascRet
            End If
        End If
        If Index = 4 And MVal(TxtGridAplicacao(Index)) = 0 Then
            TxtGridAplicacao(Index).SetFocus
            Exit Sub
        End If
        If Index = 0 Then
            SQL = "SELECT Nome,Referencia,Grupo FROM CadCCusto WHERE Codigo = " + AspTip + TxtGridAplicacao(0) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtGridAplicacao(1) = Trim(TblCons("Nome")) + " " + MNull(TblCons("Referencia"))
                Grupo = TblCons("Grupo")
                Set TblCons = Nothing
            Else
                SQL = "SELECT Codigo,Nome,Referencia FROM CadCCusto WHERE Referencia = " + AspTip + TxtGridAplicacao(0) + AspTip
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    TxtGridAplicacao(0) = TblCons("Codigo")
                    TxtGridAplicacao(1) = Trim(TblCons("Nome")) + " " + TblCons("Referencia")
                    Set TblCons = Nothing
                Else
                    TxtGridAplicacao(1) = ""
                    TxtGridAplicacao(2) = ""
                    TxtGridAplicacao(3) = ""
                    TxtGridAplicacao(4) = ""
                    TxtGridAplicacao(5) = ""
                    TxtGridAplicacao(6) = ""
                    MsgBox "Aplicação não Cadastrada", vbExclamation, "Atenção  ! ! !"
                    TxtGridAplicacao(0).SetFocus
                    Exit Sub
                End If
            End If
            Set TblCons = Nothing
        End If
        If Index = 2 And TipoContabil = True Then
            MascCpo = TxtGridAplicacao(2): Mascara: TxtGridAplicacao(2) = MascRet
            SQL = "SELECT Nome ,Contabilidade FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtGridAplicacao(2) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TxtGridAplicacao(3) = TblCons("Nome")
                TxtGridAplicacao(3).SelStart = 0
                If IsNull(TblCons("Contabilidade")) Then
                    MsgBox "Tipo Movimento Não Contabil - Não Permite Lançamento", vbExclamation, "Atenção  ! ! !"
                    TxtGridAplicacao(2) = ""
                    TxtGridAplicacao(2).SetFocus
                End If
                Set TblCons = Nothing
            Else
                TxtGridAplicacao(3) = ""
                TxtGridAplicacao(4) = ""
                TxtGridAplicacao(5) = ""
                TxtGridAplicacao(6) = ""
                MsgBox "Tipo Movimento Não Cadastrado", vbExclamation, "Atenção  ! ! !"
                TxtGridAplicacao(2).SetFocus
                Exit Sub
            End If
            Set TblCons = Nothing
        End If
        If Index = 2 Then
            SQL = " SELECT CCusto,TipoMovimento,Fator,Percentual,Valor " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " EstGemsAplicacaoTmp " + Chr(13)
            SQL = SQL + " WHERE CCusto = " + AspTip + TxtGridAplicacao(0) + AspTip
            SQL = SQL + " AND   TipoMovimento = " + AspTip + TxtGridAplicacao(2) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                If Not (IsNull(TblCons("Fator"))) Then MascTip = "9999999#,#####": MascCpo = TxtGridAplicacao(4): Mascara: TxtGridAplicacao(4) = MascRet                  'Fator
                If Not (IsNull(TblCons("Percentual"))) Then MascTip = "99#,###": MascCpo = TxtGridAplicacao(4): Mascara: TxtGridAplicacao(5) = MascRet                    'Percentual
                If Not (IsNull(TblCons("Valor"))) Then MascTip = "99999999#,##": MascCpo = TxtGridAplicacao(4): Mascara: TxtGridAplicacao(6) = MascRet                    'Valor
            End If
        End If
    End If
End Sub

'*********************************************************************************************************************************
'************************************************** PAGAR ************************************************************************
'*********************************************************************************************************************************
Private Sub CmdPagar_GotFocus(Index As Integer)
    ScrollPagar.Value = 0
    FraPagarNavega.Left = 0
    CmdPagar(Index).SetFocus
End Sub
Private Sub CmdPagar_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdPagar_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then CmdPagar(Index).SetFocus
End Sub
Private Sub CmdPagar_Click(Index As Integer)
    If TxtGridPagar(0) = "" Then
        TxtGridPagar(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsPagarTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Ordem = " + AspTip + TxtGridPagar(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO EstGemsPagarTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Ordem," + Chr(13)
        SQL = SQL + "Vencimento," + Chr(13)
        SQL = SQL + "Programacao," + Chr(13)
        SQL = SQL + "Valor," + Chr(13)
        SQL = SQL + "DescontoData," + Chr(13)
        SQL = SQL + "DescontoValor," + Chr(13)
        SQL = SQL + "Empresa) " + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
        SQL = SQL + AspTip + TxtGridPagar(0) + AspTip + "," + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtGridPagar(1): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtGridPagar(2): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)
        MascTip = "9999999#.##": MascCpo = TxtGridPagar(3): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        MascTip = "##/##/####": MascCpo = TxtGridPagar(4): Mascara
        SQL = SQL + MascRetSql + "," + Chr(13)
        MascTip = "9999999#.##": MascCpo = TxtGridPagar(5): Mascara
        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
        SQL = SQL + AspTip + TxtGridPagar(6) + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayPagar
    CalcularPrazo
    TxtGridPagar(0).SetFocus
End Sub
Private Sub CmdPagarFirst_Click()
    If Not (TblGridEstGemsPagar.EOF) Then TblGridEstGemsPagar.MoveFirst
    CmdPagarFirst.SetFocus
End Sub
Private Sub CmdPagarPrevious_Click()
    On Error Resume Next
    If Not TblGridEstGemsPagar.BOF Then TblGridEstGemsPagar.MovePrevious
    If DBGridPagar.Row < 0 Then TblGridEstGemsPagar.MoveFirst
    CmdPagarPrevious.SetFocus
End Sub
Private Sub CmdPagarNext_Click()
    If Not TblGridEstGemsPagar.EOF Then TblGridEstGemsPagar.MoveNext
    If DBGridPagar.Row < 0 Then TblGridEstGemsPagar.MoveLast
    CmdPagarNext.SetFocus
End Sub
Private Sub CmdPagarLast_Click()
    If Not (TblGridEstGemsPagar.EOF) Then TblGridEstGemsPagar.MoveLast
    CmdPagarLast.SetFocus
End Sub
Private Sub DBGridPagar_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 6
        TxtGridPagar(A) = DBGridPagar.Columns(A)
    Next A
End Sub
Private Sub TxtGridPagar_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    If Index = 1 Then
        If (TxtGridPagar(Index) = "" Or MVal(TxtGridPagar(Index)) = 0) Then
            TxtGridPagar(Index) = CStr(TblWorkEmp("Data"))
        End If
    End If
    If Index = 2 Then
        If (TxtGridPagar(2) = "" Or MVal(TxtGridPagar(2)) = 0) Then
            TxtGridPagar(2) = TxtGridPagar(1)
        End If
        If TxtGridPagar(1) = "" Then TxtGridPagar(1) = "": Exit Sub
        If TxtGridPagar(2) <> "" And CDate(TxtGridPagar(2)) < CDate(TxtGridPagar(1)) Then
            TxtGridPagar(2) = TxtGridPagar(1)
        End If
        If TxtGridPagar(2) <> "" And TxtGridPagar(4) <> "" Then
            If CDate(TxtGridPagar(4)) < CDate(TxtGridPagar(1)) Then
                TxtGridPagar(4) = TxtGridPagar(1)
            End If
        End If
    End If
    If Index = 3 Then
        If (TxtGridPagar(Index) = "" Or MVal(TxtGridPagar(Index)) = 0) Then
            '********************************************************************************************************************
            SQL = " SELECT  Sum(Valor) FROM EstGemsPagarTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                Saldo = TxtValorTotal - TblCons(0)
            Else
                Saldo = TxtValorTotal
            End If
            Set TblCons = Nothing
            MascTip = "999999999999#,##": MascCpo = Saldo: Mascara
            TxtGridPagar(Index) = MascRet
        End If
    End If
    If Index = 4 Then
        If (TxtGridPagar(Index) = "" Or MVal(TxtGridPagar(Index)) = 0) Then
            TxtGridPagar(Index) = TxtGridPagar(1)
        End If
    End If
    If Index = 6 Then
        If (TxtGridPagar(Index) = "" Or MVal(TxtGridPagar(Index)) = 0) Then
            TxtGridPagar(Index) = CStr(EmpresaBasica)
        End If
    End If
    '****************************************************************************************************************************
    TxtGridPagar(Index).SelStart = 0
    TxtGridPagar(Index).SelLength = Len(TxtGridPagar(Index))
    TxtGridPagar(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridPagar(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 0 Then Scroll = 0
    ScrollPagar.Value = Scroll
    FraPagarNavega.Left = -ScrollPagar.Value
End Sub
Private Sub TxtGridPagar_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 6 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridPagar(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridPagar(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then
        If Index = 0 Then TabNavegacao.Tab = 3: TxtAplicacao.SetFocus: Exit Sub
        Sendkeys "+{TAB}"
    End If
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridPagar_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 Then
            If TxtGridPagar(0) = "" Then
                TxtPrazo.SetFocus
                Exit Sub
            End If
        End If
        If Index = 6 Then
            CmdPagar(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridPagar_LostFocus(Index As Integer)
    TxtGridPagar(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridPagar(0) = "" And FocoPoint = False Then
        For A = 0 To 6
            TxtGridPagar(A) = ""
        Next A
        On Error Resume Next
        CalcularPrazo
        Exit Sub
    End If
    If Len(TxtGridPagar(Index)) <> 0 Then
        MascTip = ""
        If Index = 0 Then MascTip = "##"                   'Ordem
        If Index = 1 Then MascTip = "##/##/####"           'Vencimento
        If Index = 2 Then MascTip = "##/##/####"           'Programacao
        If Index = 3 Then MascTip = "99999999#,##"         'Valor
        If Index = 4 Then MascTip = "##/##/####"           'DescontoData
        If Index = 5 Then MascTip = "99999999#,##"         'DescontoValor
        If Index = 6 Then MascTip = "##"                   'Empresa
        If MascTip <> "" Then
            MascCpo = TxtGridPagar(Index): Mascara: TxtGridPagar(Index) = MascRet
        End If
        If Index = 0 Then
            MascCpo = TxtGridPagar(Index): Mascara: TxtGridPagar(Index) = MascRet
            SQL = "SELECT * FROM EstGemsPagarTmp WHERE Ordem = " + AspTip + TxtGridPagar(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 1 To 6
                    If Not (IsNull(TblCons(A + 1))) Then
                        TxtGridPagar(A) = TblCons(A + 1)
                        MascTip = "": MascMsg = ""
                        If A = 1 Then MascTip = "##/##/####"                  'Vencimento
                        If A = 2 Then MascTip = "##/##/####"                  'Programacao
                        If A = 3 Then MascTip = "99999999#,##"                'Valor
                        If A = 4 Then MascTip = "##/##/####"                  'DescontoData
                        If A = 5 Then MascTip = "99999999#,##"                'DescontoValor
                        If A = 6 Then MascTip = "##"                          'Empresa
                        If MascTip <> "" Then
                            MascCpo = TxtGridPagar(A): Mascara: TxtGridPagar(A) = MascRet
                        End If
                    Else
                        TxtGridPagar(A) = ""
                    End If
                Next A
            End If
        End If
        If Index = 2 And MVal(TxtGridPagar(Index)) = 0 Then
            TxtGridPagar(Index).SetFocus
            Exit Sub
        End If
        If Index = 1 Or Index = 2 Or Index = 4 Then
            Set Foco = Me.TxtGridPagar(Index)
            MascTip = "##/##/####": MascCpo = TxtGridPagar(Index): Mascara: TxtGridPagar(Index) = MascRet
            If Not (IsDate(TxtGridPagar(Index))) Then
                TxtGridPagar(Index) = ""
                TxtGridPagar(Index).SetFocus
                Exit Sub
            End If
            If TxtDocumentoData = "" Then
                TabNavegacao.Tab = 1
                TxtDocumentoData.SetFocus
                Exit Sub
            End If
            If CDate(TxtGridPagar(Index)) < CDate(TxtDocumentoData) Then
                MsgBox "Data Vencimento Superior a Data do Documento", vbCritical, "Atenção  ! ! !"
                TxtGridPagar(Index) = ""
                TxtGridPagar(Index).SetFocus
                Exit Sub
            End If
        End If
        If Index = 3 Then
            SQL = " SELECT  Sum(Valor) FROM EstGemsPagarTmp"
            SQL = SQL + " WHERE"
            SQL = SQL + " ORDEM <> " + AspTip + TxtGridPagar(0) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons(0))) Then
                Saldo = TblCons(0)
            Else
                Saldo = 0
            End If
            Set TblCons = Nothing
            If MVal(TxtGridPagar(3)) + Saldo > MVal(TxtValorTotal) Then
                MsgBox "Valor das parcelas superior ao total", vbExclamation, "Atenção  ! ! !"
            End If
        End If
        If Index = 5 Then
            If MVal(TxtGridPagar(5)) > MVal(TxtGridPagar(3)) * 0.5 Then
                MsgBox "Valor da desconto superior a 50%", vbExclamation, "Atenção  ! ! !"
                TxtGridPagar(Index).SetFocus
                Exit Sub
            End If
        End If
        If Index = 6 Then
            SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtGridPagar(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Empresa não Cadastrada", vbExclamation, "Atenção  ! ! !"
                TxtGridPagar(Index).SetFocus
            End If
            Set TblCons = Nothing
            If TxtGridPagar(Index) > "50" Then
                TxtPagarCalcular = ""
            End If
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** FISCAIS **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiscais_GotFocus(Index As Integer)
    ScrollFiscais.Value = 0
    FraFiscaisNavega.Left = 0
    On Error Resume Next
    CmdFiscais(0).SetFocus
End Sub
Private Sub CmdFiscais_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdFiscais_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then CmdFiscais(Index).SetFocus
End Sub
Private Sub CmdFiscais_Click(Index As Integer)
    If TxtGridFiscais(0) = "" Then
        TxtGridFiscais(0).SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    '********************************************* GRAVAR ***********************************************************************
    '****************************************************************************************************************************
    SQL = "DELETE EstGemsFiscaisTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "TipoMovimento = " + AspTip + TxtGridFiscais(0) + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "Cfop = " + AspTip + TxtGridFiscais(1) + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "Aliquota = " + AspTip + MStr(TxtGridFiscais(2)) + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + "Decreto = " + AspTip + MStr(TxtGridFiscais(3)) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        If MVal(TxtGridFiscais(1)) <> 0 Then
            SQL = "INSERT INTO EstGemsFiscaisTmp (" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "TipoMovimento," + Chr(13)
            SQL = SQL + "Cfop," + Chr(13)
            SQL = SQL + "Aliquota," + Chr(13)
            SQL = SQL + "Decreto," + Chr(13)
            SQL = SQL + "IcmsBase," + Chr(13)
            SQL = SQL + "IcmsSt," + Chr(13)
            SQL = SQL + "IcmsIsento," + Chr(13)
            SQL = SQL + "IcmsOutras," + Chr(13)
            SQL = SQL + "IpiBase," + Chr(13)
            SQL = SQL + "IpiIsento," + Chr(13)
            SQL = SQL + "IpiOutras," + Chr(13)
            SQL = SQL + "IpiCredito )" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                  'Registro
            MascTip = "###": MascCpo = TxtGridFiscais(0): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'TipoMovimento
            MascTip = "####": MascCpo = TxtGridFiscais(1): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'Cfop
            MascTip = "99#.###": MascCpo = TxtGridFiscais(2): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'Aliquota
            MascTip = "####": MascCpo = TxtGridFiscais(3): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'Decreto
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(4): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'IcmsBase
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(5): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'IcmsSt
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(6): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'IcmsIsento
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(7): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'IcmsOutras
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(8): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'IpiBase
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(9): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'IpiIsento
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(10): Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)                      'IpiOutras
            MascTip = "9999999#.##": MascCpo = TxtGridFiscais(11): Mascara
            SQL = SQL + MSqlStr(MascRet) + ")"                                'IpiCredito
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    '****************************************************************************************************************************
    DisplayFiscais
End Sub
Private Sub CmdFiscaisFirst_Click()
    If Not (TblGridEstGemsFiscais.EOF) Then TblGridEstGemsFiscais.MoveFirst
    CmdFiscaisFirst.SetFocus
End Sub
Private Sub CmdFiscaisPrevious_Click()
    On Error Resume Next
    If Not TblGridEstGemsFiscais.BOF Then TblGridEstGemsFiscais.MovePrevious
    If DBGridFiscais.Row < 0 Then TblGridEstGemsFiscais.MoveFirst
    CmdFiscaisPrevious.SetFocus
End Sub
Private Sub CmdFiscaisNext_Click()
    If Not TblGridEstGemsFiscais.EOF Then TblGridEstGemsFiscais.MoveNext
    If DBGridFiscais.Row < 0 Then TblGridEstGemsFiscais.MoveLast
    CmdFiscaisNext.SetFocus
End Sub
Private Sub CmdFiscaisLast_Click()
    If Not (TblGridEstGemsFiscais.EOF) Then TblGridEstGemsFiscais.MoveLast
    CmdFiscaisLast.SetFocus
End Sub
Private Sub DBGridFiscais_DblClick()
    If DBGridFiscais.Col = 0 Then
        SQL = "SELECT Nome FROM CadTipoMovimento WHERE Codigo = " + AspTip + DBGridFiscais.Columns(0) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MsgBox TblCons("Nome"), vbExclamation, "Atenção  ! ! !"
        Set TblCons = Nothing
    End If
    If DBGridFiscais.Col = 1 Then
        SQL = "SELECT Nome FROM LivCfop WHERE Codigo = " + AspTip + DBGridFiscais.Columns(1) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MsgBox TblCons("Nome"), vbExclamation, "Atenção  ! ! !"
        Set TblCons = Nothing
    End If
End Sub
Private Sub DBGridFiscais_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 11
        TxtGridFiscais(A) = DBGridFiscais.Columns(A)
    Next A
End Sub
Private Sub TxtGridFiscais_GotFocus(Index As Integer)
    TabNavegacao.Tab = 5
    If TxtGridFiscais(0) <> "" Then
        TxtGridFiscais(4).Locked = False
        TxtGridFiscais(5).Locked = False
        TxtGridFiscais(7).Locked = False
        LblObs2Fiscal.Visible = False
        If TipoFornecedor > "90" Then
            TxtGridFiscais(4).Locked = True
            TxtGridFiscais(5).Locked = True
            TxtGridFiscais(7).Locked = True
            LblObs2Fiscal.Visible = True
            LblObs2Fiscal = "EMITENTE TIPO MAIOR QUE 90 - NÃO PODE DIGITAR:ICMS BASE/ST/Outras"
        End If
    End If
    If Index = 1 And TxtGridFiscais(1) = "" Then TxtGridFiscais(1) = TxtCfop
    If Index = 3 And TxtGridFiscais(3) = "" Then
        SQL = "SELECT Decreto FROM CadTipoMovimento "
        SQL = SQL + " WHERE "
        SQL = SQL + " Codigo = " + AspTip + TxtGridFiscais(0) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtGridFiscais(3) = "0000"
        If Not (TblCons.EOF) Then
            If Not (IsNull(TblCons("Decreto"))) Then
                TxtGridFiscais(3) = TblCons("Decreto")
            End If
        End If
        Set TblCons = Nothing
    End If
    If Index = 0 Or Index = 1 Or Index = 3 Then MensStatusBar "[F1]-Grid"
    TxtGridFiscais(Index).SelStart = 0
    TxtGridFiscais(Index).SelLength = Len(TxtGridFiscais(Index))
    TxtGridFiscais(Index).BackColor = &H80000016
    Scroll = 0
    For A = 0 To Index
        Scroll = Scroll + TxtGridFiscais(A).Width
    Next A
    Scroll = Scroll - 8000
    If Scroll < 0 Then Scroll = 0
    ScrollFiscais.Value = Scroll
    FraFiscaisNavega.Left = -ScrollFiscais.Value
End Sub
Private Sub TxtGridFiscais_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Or Index = 1 Or Index = 3 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridFiscais(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridFiscais(Index)
            If Index = 0 Then FrmGridCadTipoMovimento.Show
            If Index = 1 Then FrmGridLivCFOP.Show
            If Index = 2 Then FrmGridLivDepartamento.Show
        End If
    End If
    If KeyCode = vbKeyUp Then
        If Index = 0 Then TabNavegacao.Tab = TabNavegacao.Tab - 1: TxtGridPagar(0).SetFocus: Exit Sub
        Sendkeys "+{TAB}"
    End If
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridFiscais_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 Then
            If TxtGridFiscais(0) = "" Then CmdOkEfetivar.SetFocus: Exit Sub
        End If
        If Index = 11 Then
            CmdFiscais(0).SetFocus
        Else
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridFiscais_LostFocus(Index As Integer)
    TxtGridFiscais(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridFiscais(0) = "" And FocoPoint = False Then
        Exit Sub
    End If
    If Len(TxtGridFiscais(Index)) <> 0 Then
        MascTip = ""
        If Index = 0 Then MascTip = "###"                  'TipoMovimento
        If Index = 1 Then MascTip = "####"                 'Cfop
        If Index = 2 Then MascTip = "999#"                 'Aliquota
        If Index = 3 Then MascTip = "####"                 'Departamento
        If Index = 4 Then MascTip = "99999999#,##"         'IcmsBase
        If Index = 5 Then MascTip = "99999999#,##"         'IcmsSt
        If Index = 6 Then MascTip = "99999999#,##"         'IcmsIsento
        If Index = 7 Then MascTip = "99999999#,##"         'IcmsOutras
        If Index = 8 Then MascTip = "99999999#,##"         'IpiBase
        If Index = 9 Then MascTip = "99999999#,##"         'IpiIsento
        If Index = 10 Then MascTip = "99999999#,##"        'IpiOutras
        If Index = 11 Then MascTip = "99999999#,##"        'IpiCredito
        If MascTip <> "" Then
            MascCpo = TxtGridFiscais(Index): Mascara: TxtGridFiscais(Index) = MascRet
        End If
        If Index = 0 Then
            MascCpo = TxtGridFiscais(Index): Mascara
            SQL = "SELECT * FROM EstGemsFiscaisTmp WHERE Aliquota = " + AspTip + TxtGridFiscais(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 1 To 11
                    If Not (IsNull(TblCons(A + 1))) Then
                        TxtGridFiscais(A) = TblCons(A + 1)
                        If A = 4 Then MascTip = "99999999#,##"        'IcmsBase
                        If A = 5 Then MascTip = "99999999#,##"        'IcmsSt
                        If A = 6 Then MascTip = "99999999#,##"        'IcmsIsento
                        If A = 7 Then MascTip = "99999999#,##"        'IcmsOutras
                        If A = 8 Then MascTip = "99999999#,##"        'IpiBase
                        If A = 9 Then MascTip = "99999999#,##"        'IpiIsento
                        If A = 10 Then MascTip = "99999999#,##"       'IpiOutras
                        If A = 11 Then MascTip = "99999999#,##"       'IpiCredito
                        If MascTip <> "" Then
                            MascCpo = TxtGridFiscais(A): Mascara: TxtGridFiscais(A) = MascRet
                        End If
                    Else
                        TxtGridFiscais(A) = ""
                    End If
                Next A
            End If
        End If
        If Index >= 4 And Index <= 11 Then
            MascTip = "99999999#,##": MascCpo = TxtGridFiscais(Index): Mascara: TxtGridFiscais(Index) = MascRet
        End If
    End If
End Sub
Private Sub TxtFreteNota_DblClick()
    If TxtFreteNota <> "X" Then TxtFreteNota = "X": Exit Sub
    If TxtFreteNota = "X" Then TxtFreteNota = "": Exit Sub
End Sub
Private Sub TxtFreteNota_GotFocus()
    TxtFreteNota.SelStart = 0
    TxtFreteNota.SelLength = Len(TxtFreteNota)
    TxtFreteNota.BackColor = &H80000016
End Sub
Private Sub TxtFreteNota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFreteNota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtFreteNota_DblClick: KeyAscii = 0
End Sub
Private Sub TxtFreteNota_LostFocus()
    TxtFreteNota.BackColor = &H80000005
    If TxtRegistro <> "" And TxtFreteNota <> "X" Then TxtFreteNota = ""
End Sub
Private Sub TxtFreteItem_DblClick()
    If TxtFreteItem <> "X" Then TxtFreteItem = "X": CmdCalcularRateio_Click: Exit Sub
    If TxtFreteItem = "X" Then TxtFreteItem = "": CmdCalcularRateio_Click: Exit Sub
End Sub
Private Sub TxtFreteItem_GotFocus()
    TxtFreteItem.SelStart = 0
    TxtFreteItem.SelLength = Len(TxtFreteItem)
    TxtFreteItem.BackColor = &H80000016
End Sub
Private Sub TxtFreteItem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFreteItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtFreteItem_DblClick: KeyAscii = 0
End Sub
Private Sub TxtFreteItem_LostFocus()
    TxtFreteItem.BackColor = &H80000005
    If TxtRegistro <> "" And TxtFreteItem <> "X" Then TxtFreteItem = ""
End Sub
Private Sub TxtFreteAliquota_GotFocus()
    TxtFreteAliquota.SelStart = 0
    TxtFreteAliquota.SelLength = Len(TxtFreteAliquota)
    TxtFreteAliquota.BackColor = &H80000016
End Sub
Private Sub TxtFreteAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFreteAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFreteAliquota_LostFocus()
    TxtFreteAliquota.BackColor = &H80000005
    If Len(TxtFreteAliquota) <> 0 Then
        MascTip = "9#": MascCpo = TxtFreteAliquota: Mascara: TxtFreteAliquota = MascRet
    End If
End Sub
Private Sub TxtDespAcesItem_GotFocus()
    TxtDespAcesItem.SelStart = 0
    TxtDespAcesItem.SelLength = Len(TxtDespAcesItem)
    TxtDespAcesItem.BackColor = &H80000016
End Sub
Private Sub TxtDespAcesItem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDespAcesItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDespAcesItem_LostFocus()
    TxtDespAcesItem.BackColor = &H80000005
    If TxtRegistro <> "" And Not (TxtDespAcesItem = "X" Or TxtDespAcesItem = "I" Or Trim(TxtDespAcesItem) = "") Then TxtDespAcesItem = ""
    If TxtRegistro <> "" And TxtDespAcesItem = "X" Then
        DespAcesRateado
    End If
    If TxtRegistro <> "" And TxtDespAcesItem = "I" Then
        DespAcesIndividual
    End If
End Sub
Private Sub TxtDespAcesAliquota_GotFocus()
    TxtDespAcesAliquota.SelStart = 0
    TxtDespAcesAliquota.SelLength = Len(TxtDespAcesAliquota)
    TxtDespAcesAliquota.BackColor = &H80000016
End Sub
Private Sub TxtDespAcesAliquota_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    'If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDespAcesAliquota_LostFocus()
    TxtDespAcesAliquota.BackColor = &H80000005
    If Len(TxtDespAcesAliquota) <> 0 Then
        MascTip = "9#": MascCpo = TxtDespAcesAliquota: Mascara: TxtDespAcesAliquota = MascRet
        DisplayProduto
    End If
End Sub
Private Sub DespAcesRateado()
    SQL = " SELECT SUM(DespAces) AS Total " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItemTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Total") = 0 Then
        TxtDespAcesItem = ""
        Set TblCons = Nothing
        Exit Sub
    End If
    CalcularRateio
End Sub
Private Sub DespAcesIndividual()
    SQL = " SELECT SUM(DespAces) AS Total " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItemTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Total") = 0 Then
        TxtDespAcesItem = ""
        Set TblCons = Nothing
        Exit Sub
    End If
    CalcularRateio
End Sub
Private Sub TxtDescontoItem_GotFocus()
    TxtDescontoItem.SelStart = 0
    TxtDescontoItem.SelLength = Len(TxtDescontoItem)
    TxtDescontoItem.BackColor = &H80000016
End Sub
Private Sub TxtDescontoItem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescontoItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescontoItem_LostFocus()
    TxtDescontoItem.BackColor = &H80000005
    If TxtRegistro <> "" And Not (TxtDescontoItem = "X" Or TxtDescontoItem = "I" Or Trim(TxtDescontoItem) = "") Then TxtDescontoItem = ""
    If TxtRegistro <> "" And TxtDescontoItem = "X" Then
        DescontoRateado
    End If
    If TxtRegistro <> "" And TxtDescontoItem = "I" Then
        DescontoIndividual
    End If
End Sub
Private Sub DescontoRateado()
    SQL = " SELECT SUM(Desconto) AS Total " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItemTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Total") = 0 Then
        TxtDescontoItem = ""
        Set TblCons = Nothing
        Exit Sub
    End If
    Me.Hide
    If TxtDescontoItem = "X" Then
        Msg = MsgBox("Deseja Marcar com [X]  TODOS  os Produtos para que o Desconto seja Rateado Proporcionalmente  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
        If Msg = vbYes Then
            SQL = "UPDATE EstGemsItemTmp SET "
            SQL = SQL + " DescontoRat = " + MSqlStr("X")
            SQL = SQL + " WHERE "
            SQL = SQL + " DescontoRat <> " + AspTip + "I" + AspTip
            SQL = SQL + " OR  "
            SQL = SQL + " DescontoRat IS NULL"
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    Me.Show
    CalcularRateio
End Sub
Private Sub DescontoIndividual()
    SQL = " SELECT SUM(Desconto) AS Total " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItemTmp" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Total") = 0 Then
        TxtDescontoItem = ""
        Set TblCons = Nothing
        Exit Sub
    End If
    Me.Hide
    Msg = MsgBox("Deseja Marcar todos os Produtos que tenha Desconto com [  I  ]" + Chr(13) + "Não serão marcados com [  I  ] os que estão com [ X ] ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbYes Then
        SQL = "UPDATE EstGemsItemTmp SET "
        SQL = SQL + " DescontoRat =  " + AspTip + "I" + AspTip
        SQL = SQL + " WHERE "
        SQL = SQL + " (DescontoRat <> " + MSqlStr("X")
        SQL = SQL + " OR  "
        SQL = SQL + " DescontoRat IS NULL)"
        SQL = SQL + " AND  "
        SQL = SQL + " Desconto <> " + MSqlStr("0")
        AbreTabela.SqlSELECT (SQL)
    End If
    Me.Show
    CalcularRateio
End Sub
Private Sub CmdZerar_Click()
    Me.Hide
    Msg = MsgBox("Deseja Zerar todos os Fretes,Desp.Acessorias e Descontos dos produtos  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbYes Then
        Me.Show
        DoEvents
        TxtDescontoItem = ""
        TxtDespAcesItem = ""
        TxtDespAcesAliquota = ""
        SQL = "UPDATE EstGemsItemTmp SET "
        SQL = SQL + " SegFrete = " + MSqlStr("0") + ","
        SQL = SQL + " DespAces = " + MSqlStr("0") + ","
        SQL = SQL + " DescontoPer = " + MSqlStr("0") + ","
        SQL = SQL + " Desconto = " + MSqlStr("0") + ","
        SQL = SQL + " DescontoRat =  " + AspTip + "" + AspTip
        AbreTabela.SqlSELECT (SQL)
        MascTip = "999999999999#,##": MascCpo = "0": Mascara: TxtSegFrete = MascRet
        MascTip = "999999999999#,##": MascCpo = "0": Mascara: TxtDespAces = MascRet
        MascTip = "999999999999#,##": MascCpo = "0": Mascara: TxtDescontoProduto = MascRet
        MascTip = "999999999999#,##": MascCpo = "0": Mascara: TxtDespDiversas = MascRet
        MascTip = "999999999999#,##": MascCpo = "0": Mascara: TxtDespDiversasTr = MascRet
        DisplayProduto
        TxtGridProduto(0).SetFocus
    End If
    Me.Show
End Sub
Private Sub CmdCalcularRateio_Click()
    CalcularRateio
End Sub
Private Sub CalcularRateio()
    If Opcao = "V" Then Exit Sub
    If IntegracaoTerceiros = True Then Exit Sub
    Me.Show
    DoEvents
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '********************************************* FRETE ************************************************************************
    '****************************************************************************************************************************
    '********************************************* DESCONTO *********************************************************************
    '****************************************************************************************************************************
    If TxtDescontoItem = "X" Then
        SQL = " SELECT Count(*) AS QtdItem, Sum(Total) AS Total, Sum(Desconto) AS TotalDesconto  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp" + Chr(13)
        SQL = SQL + " WHERE DescontoRat = " + MSqlStr("X")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Items = TblCons("QtdItem")
        Total = TblCons("Total")
        TotalDesconto = TblCons("TotalDesconto")
        TotalDescontoRat = TblCons("TotalDesconto")
        Set TblCons = Nothing
        PerRat = TotalDesconto / Total * 100
        '************************************************************************************************************************
        SQL = " SELECT Produto, Total " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp" + Chr(13)
        SQL = SQL + " WHERE DescontoRat = " + MSqlStr("X")
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Rateio = Int((PerRat / 100 * TblCons("Total")) * 100 + 0.5) / 100
                TotalDescontoRat = TotalDescontoRat - Rateio
                Items = Items - 1
                If Items = 0 Then
                    Rateio = Rateio + TotalDescontoRat
                End If
                SQL = "UPDATE EstGemsItemTmp SET "
                SQL = SQL + " Desconto = " + AspTip + MStr(Rateio) + AspTip + ","
                If TotalDesconto <> 0 Then
                    SQL = SQL + " DescontoPer = " + AspTip + MStr(PerRat) + AspTip
                Else
                    SQL = SQL + " DescontoPer = " + AspTip + MStr(0) + AspTip
                End If
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Produto =  " + MSqlStr(TblCons("Produto"))
                SQL = SQL + " AND DescontoRat = " + MSqlStr("X")
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        MascTip = "999999999999#,##": MascCpo = MVal(TotalDesconto): Mascara: TxtDesconto = MascRet
    End If
    '****************************************************************************************************************************
    '********************************************* DESPESA ACESSORIA ************************************************************
    '****************************************************************************************************************************
    If TxtDespAcesItem = "X" Then
        SQL = " SELECT Count(*) AS QtdItem, Sum(Total) AS Total, Sum(DespAces) AS TotalDespAces  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Items = TblCons("QtdItem")
        Total = TblCons("Total")
        TotalDespAces = TblCons("TotalDespAces")
        TotalDespAcesRat = TblCons("TotalDespAces")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT Produto, Total " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Rateio = Int((TotalDespAces / Total * TblCons("Total")) * 100 + 0.5) / 100
                TotalDespAcesRat = TotalDespAcesRat - Rateio
                Items = Items - 1
                If Items = 0 Then
                    Rateio = Rateio + TotalDespAcesRat
                End If
                SQL = "UPDATE EstGemsItemTmp SET "
                SQL = SQL + " DespAces = " + AspTip + MStr(Rateio) + AspTip + ""
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Produto =  " + MSqlStr(TblCons("Produto"))
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        MascTip = "999999999999#,##": MascCpo = TotalDespAces: Mascara: TxtDespAces = MascRet
    End If
    '****************************************************************************************************************************
    '********************************************* FRETE ************************************************************************
    '****************************************************************************************************************************
    If TxtFreteItem = "X" Then
        SQL = " SELECT Count(*) AS QtdItem, Sum(Total) AS Total, Sum(SegFrete) AS TotalFrete  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Items = TblCons("QtdItem")
        Total = TblCons("Total")
        TotalFrete = TblCons("TotalFrete")
        TotalFreteRat = TblCons("TotalFrete")
        Set TblCons = Nothing
        '************************************************************************************************************************
        SQL = " SELECT Produto, Total " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Rateio = Int((TotalFrete / Total * TblCons("Total")) * 100 + 0.5) / 100
                TotalFreteRat = TotalFreteRat - Rateio
                Items = Items - 1
                If Items = 0 Then
                    Rateio = Rateio + TotalFreteRat
                End If
                SQL = "UPDATE EstGemsItemTmp SET "
                SQL = SQL + " SegFrete = " + AspTip + MStr(Rateio) + AspTip + ""
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Produto =  " + MSqlStr(TblCons("Produto"))
                AbreTabela.SqlSELECT (SQL)
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        MascTip = "999999999999#,##": MascCpo = MNull(TotalFrete): Mascara: TxtSegFrete = MascRet
    End If
    SQL = "UPDATE EstGemsItemTmp SET "
    SQL = SQL + " BaseIpi = Total + DespAces - Desconto ,"
    SQL = SQL + " BaseIcms = (Total + DespAces - Desconto) * (100-Reducao) / 100"
    AbreTabela.SqlSELECT (SQL)
    DisplayProduto
    Screen.MousePointer = 0
End Sub
Private Sub TxtGridProdutoSeq_GotFocus()
    If TxtRegistro <> "" And TxtGridProdutoSeq = "" Then TxtGridProdutoSeq = "12,000"
    TxtGridProdutoSeq.SelStart = 0
    TxtGridProdutoSeq.SelLength = Len(TxtGridProdutoSeq)
    TxtGridProdutoSeq.BackColor = &H80000016
End Sub
Private Sub TxtGridProdutoSeq_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridProdutoSeq_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGridProdutoSeq_LostFocus()
    TxtGridProdutoSeq.BackColor = &H80000005
    If Len(TxtGridProdutoSeq) <> 0 Then
        MascTip = "######": MascCpo = TxtGridProdutoSeq: Mascara: TxtGridProdutoSeq = MascRet
    End If
End Sub
Private Sub TxtRegFiscal_DblClick()
    If TxtRegistro = "" Then Exit Sub
    If TxtRegFiscal = "" Or MVal(TxtRegFiscal) <> 0 Then TxtRegFiscal = TxtEmpresa + Format(TxtData, "MMYY") + Right(TxtRegistro, 4)
    If Fisco = True Then
        If Not (TxtTipoGems = "1" Or TxtTipoGems = "2") Then
            MsgBox "Tipo de Gems :" + TxtTipoGems + vbCrLf + vbCrLf + "Diferente de 1 ou 2 ", vbExclamation, "Atenção  ! ! !"
            Exit Sub
        End If
        If TxtEmpresaEntrada <> EmpresaBasica Then
            MsgBox "Empresa de Entrada :" + TxtEmpresaEntrada + vbCrLf + vbCrLf + "Diferente de " + EmpresaBasica, vbExclamation, "Atenção  ! ! !"
            Exit Sub
        End If
        If Format(CDate(TxtData), "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then
            MsgBox "Data de Entrada : " + TxtData + vbCrLf + vbCrLf + "Não pertence ao mês " + CStr(Format(TblWorkEmp("Data"), "MM/YYYY")), vbExclamation, "Atenção  ! ! !"
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Count(*) FROM EstGemsFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        Set TblCons = Nothing
        MsgBox "Favor Calcular Fiscais", vbExclamation, "Atenção  ! ! !"
        Exit Sub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If Fisco = True Then
        '************************************************************************************************************************
        TxtRegFiscal.Locked = False
        '************************************************************************************************************************
    End If
    If TxtRegFiscal <> "" Then Exit Sub
    Dim EmpIn As String
    If Fisco = True Then
        '************************************************************************************************************************
        EmpIn = "(" + MSqlStr(EmpresaBasica) + ")"
        '************************************************************************************************************************
        '************************************************************************************************************************
        DtIni = "01/" + Format(TblWorkEmp("Data"), "MM/YYYY")
        MascTip = "##/##/####": MascCpo = DtIni: Mascara: DtIni = MascRetSql
        MaxData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
        For A = 1 To 31
            If Format((CDate(TblWorkEmp("Data")) + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
            MaxData = Format((CDate(TblWorkEmp("Data")) + A), "DD/MM/YYYY")
        Next A
        MascTip = "##/##/####": MascCpo = MaxData: Mascara: DtFin = MascRetSql
        '************************************************************************************************************************
    End If
End Sub

Private Sub TxtRegFiscal_GotFocus()
    If TipoContabil = False Then TxtRegFiscal = "": Exit Sub
    TxtRegFiscal.SelStart = 0
    TxtRegFiscal.SelLength = Len(TxtRegFiscal)
    TxtRegFiscal.BackColor = &H80000016
End Sub
Private Sub TxtRegFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegFiscal_LostFocus()
    TxtRegFiscal.BackColor = &H80000005
    If Len(TxtRegFiscal) <> 0 Then
        MascTip = "####": MascCpo = Right(TxtRegFiscal, 4): Mascara: TxtRegFiscal = TxtEmpresa + CStr(Format(TxtData, "MMYY")) + MascRet
        TestaRegFiscal
    End If
    If Fisco = True Then
        TxtRegFiscal.Locked = False
    Else
        TxtRegFiscal.Locked = True
    End If
End Sub
Private Sub TestaRegFiscal()
    SQL = "SELECT Registro FROM EstGems"
    SQL = SQL + " WHERE"
    SQL = SQL + " Registro <> " + MSqlStr(TxtRegistro)
    SQL = SQL + " AND"
    SQL = SQL + " RegFiscal = " + AspTip + TxtRegFiscal + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "RegFiscal já cadastrado para a GEMS número " + TblCons("Registro"), vbExclamation, "Atenção  ! ! !"
        TxtRegFiscal.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtContabilCalcular_DblClick()
    If Trim(TxtContabilCalcular) = "" Then TxtContabilCalcular = "X":  Exit Sub
    If TxtContabilCalcular = "X" Then TxtContabilCalcular = "":  Exit Sub
End Sub
Private Sub TxtContabilCalcular_GotFocus()
    TxtContabilCalcular.SelStart = 0
    TxtContabilCalcular.SelLength = Len(TxtContabilCalcular)
    TxtContabilCalcular.BackColor = &H80000016
End Sub
Private Sub TxtContabilCalcular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtContabilCalcular_DblClick: KeyAscii = 0
End Sub
Private Sub TxtContabilCalcular_LostFocus()
    TxtContabilCalcular.BackColor = &H80000005
End Sub
Private Sub TxtFiscaisCalcular_DblClick()
    If Trim(TxtFiscaisCalcular) = "" Then TxtFiscaisCalcular = "X": Exit Sub
    If TxtFiscaisCalcular = "X" Then TxtFiscaisCalcular = "": Exit Sub
End Sub
Private Sub TxtFiscaisCalcular_GotFocus()
    TxtFiscaisCalcular.SelStart = 0
    TxtFiscaisCalcular.SelLength = Len(TxtFiscaisCalcular)
    TxtFiscaisCalcular.BackColor = &H80000016
End Sub
Private Sub TxtFiscaisCalcular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtFiscaisCalcular_DblClick: KeyAscii = 0
End Sub
Private Sub TxtFiscaisCalcular_LostFocus()
    TxtFiscaisCalcular.BackColor = &H80000005
End Sub
Private Sub TxtObservacaoFiscal_GotFocus()
    TxtObservacaoFiscal.SelStart = 0
    TxtObservacaoFiscal.SelLength = Len(TxtObservacaoFiscal)
    TxtObservacaoFiscal.BackColor = &H80000016
End Sub
Private Sub TxtObservacaoFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacaoFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Not (TxtTipoGems = "4" Or TxtTipoGems = "5" Or TxtTipoGems = "7" Or TxtTipoGems = "8") Then
            If FraPagarPrincipal.Enabled = True Then
                CalcularPagar
                TabNavegacao.Tab = 4
                TxtGridPagar(0).SetFocus
                Exit Sub
            Else
                TabNavegacao.Tab = 5
                TxtGridFiscais(0).SetFocus
                Exit Sub
            End If
        Else
            Botao_Gravar
        End If
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacaoFiscal_LostFocus()
    TxtObservacaoFiscal.BackColor = &H80000005
End Sub
Private Sub TxtImportacao_GotFocus()
    TxtImportacao.SelStart = 0
    TxtImportacao.SelLength = Len(TxtImportacao)
    TxtImportacao.BackColor = &H80000016
End Sub
Private Sub TxtImportacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtImportacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtImportacao_LostFocus()
    TxtImportacao.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtImportacaoNumero_GotFocus()
    TxtImportacaoNumero.SelStart = 0
    TxtImportacaoNumero.SelLength = Len(TxtImportacaoNumero)
    TxtImportacaoNumero.BackColor = &H80000016
End Sub
Private Sub TxtImportacaoNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtImportacaoNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtImportacaoNumero_LostFocus()
    TxtImportacaoNumero.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtChaveNfe_GotFocus()
    TxtChaveNfe.SelStart = 0
    TxtChaveNfe.SelLength = Len(TxtChaveNfe)
    TxtChaveNfe.BackColor = &H80000016
End Sub
Private Sub TxtChaveNfe_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtChaveNfe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtChaveNfe_LostFocus()
    TxtChaveNfe.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtChaveCte_GotFocus()
    TxtChaveCte.SelStart = 0
    TxtChaveCte.SelLength = Len(TxtChaveCte)
    TxtChaveCte.BackColor = &H80000016
End Sub
Private Sub TxtChaveCte_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtChaveCte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtChaveCte_LostFocus()
    TxtChaveCte.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtIndPgto_GotFocus()
    TxtIndPgto.SelStart = 0
    TxtIndPgto.SelLength = Len(TxtIndPgto)
    TxtIndPgto.BackColor = &H80000016
End Sub
Private Sub TxtIndPgto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndPgto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("0") Or KeyAscii = Asc("1") Or KeyAscii = Asc("9")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndPgto_LostFocus()
    TxtIndPgto.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub CmdProdutoIcms_Click()
    CmdProduto_Click (2)
End Sub
Private Sub CmdGareGnre_Click()
    If FraGare.Visible = True Then FraGare.Visible = False: Exit Sub
    If FraGare.Visible = False Then FraGare.Visible = True: Exit Sub
End Sub
Private Sub TestaGnre()
    If Timer - TestaGnreOk < 5 Then Exit Sub
    TestaGnreOk = Timer
    If Right(LblDocumentoEmitenteDescricao, 2) <> EmpresaUF And Right(LblDocumentoEmitenteDescricao, 2) <> "" Then
        SQL = "SELECT COUNT(*) FROM EstGemsItemTmp" + Chr(13)
        SQL = SQL + " WHERE Registro = " + MSqlStr(TxtRegistro)
        SQL = SQL + " AND  Decreto||'-" + Right(LblDocumentoEmitenteDescricao, 2) + "-" + TxtCfop + "' IN (SELECT Chave FROM LivDepartamento WHERE IcmsSituacao = UPPER('ST'))" + Chr(13)
        Set TblConsSt = AbreTabela.SqlSELECT(SQL)
        If TblConsSt(0) = 0 Then
           CmdGareGnre.Visible = False
        Else
           CmdGareGnre.Visible = True
        End If
        Set TblConsSt = Nothing
    Else
        CmdGareGnre.Visible = False
    End If
    DoEvents
End Sub
Private Sub TxtGnreValor_GotFocus()
    TxtGnreValor.SelStart = 0
    TxtGnreValor.SelLength = Len(TxtGnreValor)
    TxtGnreValor.BackColor = &H80000016
End Sub
Private Sub TxtGnreValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGnreValor_LostFocus()
    TxtGnreValor.BackColor = &H80000005
    'CmdGnre_Click
    If Len(TxtGareValor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtGnreValor: Mascara: TxtGnreValor = MascRet
    End If
End Sub
Private Sub CmdGnre_Click()
    If Right(LblDocumentoEmitenteDescricao, 2) <> EmpresaUF And Right(LblDocumentoEmitenteDescricao, 2) <> "" Then
        TxtGnreValor.ToolTipText = "A Pagar pelo Fornecedor"
        TxtGareValor.ToolTipText = "A Pagar na Data da Entrada da Nota Fiscal no Estado"
        If ChkGareNaoCalc.Value = 0 Then
           TxtGareValor = ""
        End If
    End If
    '************************************************************************************************************************
    If TxtTipoGems = "1" And Left(TxtCfop, 1) = "2" Then
        SQL = " SELECT Produto,Quantidade,Reducao,Icms,Total,Ipi FROM EstGemsItemTmp "
        Set TblConsGare = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsGare.EOF) Then
           TblConsGare.MoveFirst
           VrGnreTotal = 0
           VrGareTotal = 0
           While Not (TblConsGare.EOF)
              Iva_Pvv = UCase(Vinculo_PVV(TblConsGare("Produto"), TxtDocumentoData))
              Iva = 0
              Pvv = 0
              If Iva_Pvv <> "" Then
                 If MLeft(Iva_Pvv, ":") = UCase("IVA") Then
                    Iva = MVal(MRight(Iva_Pvv, ":"))
                    '************************************************************************************************************************
                    SQL = " SELECT * FROM (" + Chr(13)
                    SQL = SQL + "           SELECT Decreto,ROWNUM AS Ordem" + Chr(13)
                    SQL = SQL + "           FROM  CadProdutoDecreto" + Chr(13)
                    SQL = SQL + "           WHERE Codigo = " + MSqlStr(TblConsGare("Produto")) + Chr(13)
                    SQL = SQL + "           AND   Data  <= " + MSqlDat(TxtDocumentoData) + Chr(13)
                    SQL = SQL + "           ORDER BY Data DESC" + Chr(13)
                    SQL = SQL + "          )"
                    SQL = SQL + " WHERE Ordem = 2"
                    Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                    If TblConsDecr.EOF Then
                        Ms = MCenterSt("Não Cadastrado o Decreto", 50) + Chr(13) + Chr(13)
                        Ms = Ms + MCenterSt("Anterior para o PRODUTO :" + TblConsGare("Produto"), 50)
                        MsgBox Ms, vbCritical, "Atenção !!!"
                        VrGareTotal = 0
                        VrGnreTotal = 0
                        Set TblConsDecr = Nothing
                        GoTo Exit_Sub
                    End If
                    '************************************************************************************************************************
                    DecretoAnterior = TblConsDecr("Decreto")
                    Set TblConsDecr = Nothing
                    '************************************************************************************************************************
                    ChaveDecreto = DecretoAnterior + "-" + Right(LblDocumentoEmitenteDescricao, 2) + "-" + TxtCfop
                    '************************************************************************************************************************
                    SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                    SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                    SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                    Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                    If TblConsDecr.EOF Then
                        Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                        Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                        Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO :" + TblConsGare("Produto"), 50)
                        MsgBox Ms, vbCritical, "Atenção !!!"
                        VrGareTotal = 0
                        VrGnreTotal = 0
                        Set TblConsDecr = Nothing
                        GoTo Exit_Sub
                    End If
                    AliquotaBase = TblConsDecr("IcmsAliquota")
                    ReducaoBase = TblConsDecr("Reducao")
                    Set TblConsDecr = Nothing
                    '************************************************************************************************************************
                    ChaveDecreto = DecretoAnterior + "-SP-1102"
                    '************************************************************************************************************************
                    SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                    SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                    SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                    Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                    If TblConsDecr.EOF Then
                        Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                        Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                        Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO :" + TblConsGare("Produto"), 50)
                        MsgBox Ms, vbCritical, "Atenção !!!"
                        VrGareTotal = 0
                        VrGnreTotal = 0
                        Set TblConsDecr = Nothing
                        GoTo Exit_Sub
                    End If
                    Aliquota = TblConsDecr("IcmsAliquota")
                    Reducao = TblConsDecr("Reducao")
                    Set TblConsDecr = Nothing
                    '************************************************************************************************************************
                    VrProduto = TblConsGare("Total") + TblConsGare("Ipi")
                    VrGnreImposto = (TblConsGare("Total") * AliquotaBase * ReducaoBase / 100 / 100)
                    VrGnre = (VrProduto * (1 + Iva / 100) * (Aliquota * Reducao / 100 / 100)) - VrGnreImposto
                    '************************************************************************************************************************
                    VrIvaAjustado = (TblConsGare("Total") + TblConsGare("Ipi")) * (1 + Iva / 100) * (1 - AliquotaBase * ReducaoBase / 100 / 100) / (1 - Aliquota * Reducao / 100 / 100)
                    VrImpostoAjustado = Int(VrIvaAjustado * Aliquota + 0.5) / 100
                    '************************************************************************************************************************
                    VrGnreTotal = VrGnreTotal + VrGnre
                    VrImposto = VrImpostoAjustado - VrGnreImposto
                    '************************************************************************************************************************
                    VrGareTotal = VrGareTotal + Int(VrImposto * 100 + 0.5) / 100
                 Else
                    Pvv = MVal(MRight(Iva_Pvv, ":"))
                    '************************************************************************************************************************
                    SQL = " SELECT * FROM (" + Chr(13)
                    SQL = SQL + "           SELECT Decreto,ROWNUM AS Ordem" + Chr(13)
                    SQL = SQL + "           FROM  CadProdutoDecreto" + Chr(13)
                    SQL = SQL + "           WHERE Codigo = " + MSqlStr(TblConsGare("Produto")) + Chr(13)
                    SQL = SQL + "           AND   Data  <= " + MSqlDat(TxtDocumentoData) + Chr(13)
                    SQL = SQL + "           ORDER BY Data DESC" + Chr(13)
                    SQL = SQL + "          )"
                    SQL = SQL + " WHERE Ordem = 2"
                    Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                    If TblConsDecr.EOF Then
                        Ms = MCenterSt("Não Cadastrado o Decreto", 50) + Chr(13) + Chr(13)
                        Ms = Ms + MCenterSt("Anterior para o PRODUTO :" + TblConsGare("Produto"), 50)
                        MsgBox Ms, vbCritical, "Atenção !!!"
                        VrGareTotal = 0
                        Set TblConsDecr = Nothing
                        GoTo Exit_Sub
                    End If
                    '************************************************************************************************************************
                    DecretoAnterior = TblConsDecr("Decreto")
                    Set TblConsDecr = Nothing
                    '************************************************************************************************************************
                    ChaveDecreto = DecretoAnterior + "-" + Right(LblDocumentoEmitenteDescricao, 2) + "-" + TxtCfop
                    '************************************************************************************************************************
                    SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                    SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                    SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                    Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                    If TblConsDecr.EOF Then
                        Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                        Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                        Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO :" + TblConsGare("Produto"), 50)
                        MsgBox Ms, vbCritical, "Atenção !!!"
                        VrGareTotal = 0
                        Set TblConsDecr = Nothing
                        GoTo Exit_Sub
                    End If
                    AliquotaBase = TblConsDecr("IcmsAliquota")
                    ReducaoBase = TblConsDecr("Reducao")
                    Set TblConsDecr = Nothing
                    '************************************************************************************************************************
                    ChaveDecreto = DecretoAnterior + "-SP-1102"
                    '************************************************************************************************************************
                    SQL = " SELECT IcmsAliquota,IcmsBase AS Reducao" + Chr(13)
                    SQL = SQL + " FROM  LivDepartamento" + Chr(13)
                    SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                    Set TblConsDecr = AbreTabela.SqlSELECT(SQL)
                    If TblConsDecr.EOF Then
                        Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                        Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                        Ms = Ms + MCenterSt("Decreto Anterior para o PRODUTO :" + TblConsGare("Produto"), 50)
                        MsgBox Ms, vbCritical, "Atenção !!!"
                        VrGareTotal = 0
                        Set TblConsDecr = Nothing
                        GoTo Exit_Sub
                    End If
                    Aliquota = TblConsDecr("IcmsAliquota")
                    Reducao = TblConsDecr("Reducao")
                    Set TblConsDecr = Nothing
                    '************************************************************************************************************************
                    VrProduto = TblConsGare("Total") + TblConsGare("Ipi")
                    VrGnreImposto = (TblConsGare("Total") * AliquotaBase * ReducaoBase / 100 / 100)
                    VrGnre = (VrProduto * Pvv * (Aliquota * Reducao / 100 / 100)) - VrGnreImposto
                    '************************************************************************************************************************
                    VrIvaAjustado = (TblConsGare("Total") + TblConsGare("Ipi")) * Pvv * (1 - AliquotaBase * ReducaoBase / 100 / 100) / (1 - Aliquota * Reducao / 100 / 100)
                    VrImpostoAjustado = Int(VrIvaAjustado * Aliquota + 0.5) / 100
                    '************************************************************************************************************************
                    VrGnre = VrGnre + VrGnreImposto
                    VrImposto = VrImpostoAjustado
                    '************************************************************************************************************************
                    VrGareTotal = VrGareTotal + Int(VrImposto * 100 + 0.5) / 100
                 End If
              End If
              '************************************************************************************************************************
              TblConsGare.MoveNext
           Wend
        End If
        Set TblConsGare = Nothing
        TxtGnreValor.ToolTipText = "A Pagar pelo Fornecedor R$ = " + MFormat(VrGnreTotal, "9.999.999.99#,##")
        TxtGareValor.ToolTipText = "A Pagar na Data da Entrada da Nota Fiscal no Estado R$ = " + MFormat(VrGareTotal, "9.999.999.99#,##")
        If ChkGareNaoCalc.Value = 0 Then
            TxtGnreValor = MFormat(TxtGnreValor, "999999999.99#,##")
            TxtGareValor = MFormat(VrGareTotal - MVal(TxtGnreValor), "999999999.99#,##")
            If MVal(TxtGareValor) = 0 And MVal(TxtGnreData) = 0 Then GoTo Exit_Sub
            If MVal(TxtGareValor) > 0 And MVal(TxtGnreData) = 0 Then
               TxtGnreData = TxtData
            Else
               TxtGnreData = TxtDocumentoData
            End If
        End If
    End If
Exit_Sub:
End Sub
Private Sub TxtGnreData_GotFocus()
    TxtGnreData.SelStart = 0
    TxtGnreData.SelLength = Len(TxtGnreData)
    TxtGnreData.BackColor = &H80000016
End Sub
Private Sub TxtGnreData_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGnreData_LostFocus()
    TxtGnreData.BackColor = &H80000005
    If TxtGnreData <> "" Then
        MascTip = "##/##/####": MascCpo = TxtGnreData: Mascara: TxtGnreData = MascRet
        '************************************************************************************************************************
        If MVal(TxtGnreData) <> 0 And CDate(TxtGnreData) < CDate(TxtDocumentoData) Then
           If ChkGareNaoCalc.Value = 0 Then
              MsgBox "Data Invalida, menor que emissão ...", vbExclamation, "Atenção  ! ! !"
              TxtGnreData.SetFocus
           End If
        End If
    End If
End Sub
Private Sub TxtGarePagamento_GotFocus()
    TxtGarePagamento.SelStart = 0
    TxtGarePagamento.SelLength = Len(TxtGarePagamento)
    TxtGarePagamento.BackColor = &H80000016
End Sub
Private Sub TxtGarePagamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGarePagamento_LostFocus()
    TxtGarePagamento.BackColor = &H80000005
    If TxtGarePagamento <> "" Then
        MascTip = "##/##/####": MascCpo = TxtGarePagamento: Mascara: TxtGarePagamento = MascRet
        '************************************************************************************************************************
        If MVal(TxtGarePagamento) <> 0 And CDate(TxtGarePagamento) < CDate(TxtDocumentoPagamento) Then
           If ChkGareNaoCalc.Value = 0 Then
              MsgBox "Pagamento Invalida, menor que emissão ...", vbExclamation, "Atenção  ! ! !"
              TxtGarePagamento.SetFocus
           End If
        End If
    End If
End Sub
Private Sub TxtGareDocumento_GotFocus()
    TxtGareDocumento.SelStart = 0
    TxtGareDocumento.SelLength = Len(TxtGareDocumento)
    TxtGareDocumento.BackColor = &H80000016
End Sub
Private Sub TxtGareDocumento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGareDocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGareDocumento_LostFocus()
    TxtGareDocumento.BackColor = &H80000005
End Sub
Private Sub TxtGareAutenticacao_GotFocus()
    TxtGareAutenticacao.SelStart = 0
    TxtGareAutenticacao.SelLength = Len(TxtGareAutenticacao)
    TxtGareAutenticacao.BackColor = &H80000016
End Sub
Private Sub TxtGareAutenticacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGareAutenticacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": CmdGareGnre_Click: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGareAutenticacao_LostFocus()
    TxtGareAutenticacao.BackColor = &H80000005
End Sub
Private Sub TxtGareValor_GotFocus()
    TxtGareValor.SelStart = 0
    TxtGareValor.SelLength = Len(TxtGareValor)
    TxtGareValor.BackColor = &H80000016
End Sub
Private Sub TxtGareValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPagarCalcular_DblClick()
    If Trim(TxtPagarCalcular) = "" Then TxtPagarCalcular = "X": Exit Sub
    If TxtPagarCalcular = "X" Then TxtPagarCalcular = "": Exit Sub
End Sub
Private Sub TxtPagarCalcular_GotFocus()
    TxtPagarCalcular.SelStart = 0
    TxtPagarCalcular.SelLength = Len(TxtPagarCalcular)
    TxtPagarCalcular.BackColor = &H80000016
End Sub
Private Sub TxtPagarCalcular_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtPagarCalcular_DblClick: KeyAscii = 0
End Sub
Private Sub TxtPagarCalcular_LostFocus()
    TxtPagarCalcular.BackColor = &H80000005
End Sub
Private Sub CalcularTotal()
    If Opcao = "V" Then Exit Sub
    If IntegracaoTerceiros = True Then Exit Sub
    If CalculoTotal = False Then Exit Sub
    CalculoTotal = False
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " SUM(NVL(Total,0) + NVL(DespAces,0) - NVL(Desconto,0) + NVL(Ipi,0)) AS Total , SUM(Desconto) AS Desconto "
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItemTmp  "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If MVal(TblCons("Total")) <> 0 Then
        TotalDescontoProduto = 0: If Not (IsNull(TblCons("Desconto"))) Then TotalDescontoProduto = TblCons("Desconto") + 0.005
        TotalValorTotal = 0: If Not (IsNull(TblCons("Total"))) Then TotalValorTotal = TblCons("Total") + 0.005
        Set TblCons = Nothing
        TotalValorTotal = TotalValorTotal + MVal(TxtIcmsSt) + MVal(TxtDespDiversas) + MVal(TxtDespDiversasTr)
        '************************************************************************************************************************
        If TxtFreteNota = "X" Then
            TotalValorTotal = TotalValorTotal + MVal(TxtSegFrete)
        End If
        '************************************************************************************************************************
        MascTip = "999999999999#,##": MascCpo = TotalDescontoProduto: Mascara: TxtDescontoProduto = MascRet
        MascTip = "999999999999#,##": MascCpo = TotalValorTotal: Mascara: TxtValorTotal = MascRet
        '************************************************************************************************************************
        TxtValorContabil = TxtValorTotal
        LblNavegacaoDescricao
    End If
End Sub
Private Sub Calcular()
    If Opcao = "V" Then Exit Sub
    If IntegracaoTerceiros = True Then Exit Sub
    '****************************************************************************************************************************
    If TxtFiscaisCalcular = "" Then Exit Sub
    If TxtTipoMovimento = "" Then Exit Sub
    '****************************************************************************************************************************
    DescricaoDocumentoEmitente
    If TxtDocumentoEspecie = "" Then TxtDocumentoEspecie = "NF"
    '****************************************************************************************************************************
    TxtDespAcesAliquota = PFormat(TxtDespAcesAliquota, "##")
    TxtFreteAliquota = PFormat(TxtFreteAliquota, "##")
    '****************************************************************************************************************************
    If TxtTipoGems = "1" Or TxtTipoGems = "4" Or TxtTipoGems = "6" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then CalcularAplicacao
    If TxtTipoGems = "1" Or TxtTipoGems = "6" Then CalcularDesconto
    If TxtTipoGems = "1" Or TxtTipoGems = "6" Then CalcularPagar
    '****************************************************************************************************************************
    SQL = "SELECT Fiscal, Contabil FROM CobDocTipo " + Chr(13)
    SQL = SQL + " WHERE Codigo = " + AspTip + TxtDocumentoEspecie + AspTip
    Set TblConsTipoFiscal = AbreTabela.SqlSELECT(SQL)
    TpEspContabil = TblConsTipoFiscal("Contabil")
    TpEspFiscal = TblConsTipoFiscal("Fiscal")
    Set TblConsTipoFiscal = Nothing
    '****************************************************************************************************************************
    If Left(TxtCfop, 1) = "0" Or (Left(TxtCfop, 1) <= "2" And (Right(TxtCfop, 3) = "601" Or Right(TxtCfop, 3) = "604")) Or IsNull(TpEspFiscal) Or TipoMovimentoEntrada = False Or EspecieMovimentoEntrada = False Then
        If (TxtTipoGems = "1" Or TxtTipoGems = "2") And IsNull(TpEspContabil) Then TxtContabilCalcular = ""
        '************************************************************************************************************************
        ' LANCAMENTO DE CIAPS
        '************************************************************************************************************************
        If Not (TxtTipoMovimento = "403" And TxtTipoGems = "1" And MVal(TxtValorContabil) = 0 And MVal(TxtIcms) <> 0) Then
            If (Left(TxtCfop, 1) <= "2") = True And (Right(TxtCfop, 3) = "601" Or Right(TxtCfop, 3) = "604") Then TxtFiscaisCalcular = "": TxtCfop = "0000"
        End If
        '************************************************************************************************************************
        SQL = "SELECT Decreto FROM CadTipoMovimento " + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
        Set TblConsTipoMovimento = AbreTabela.SqlSELECT(SQL)
        Decreto = TblConsTipoMovimento("Decreto")
        Set TblConsTipoMovimento = Nothing
        '************************************************************************************************************************
        SQL = "DELETE EstGemsFiscaisTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        If TxtCfop <> "0000" And Not (IsNull(TpEspFiscal)) And Not (IsNull(Decreto)) Then
            '********************************************************************************************************************
            SQL = "INSERT INTO EstGemsFiscaisTmp (" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "TipoMovimento," + Chr(13)
            SQL = SQL + "Cfop," + Chr(13)
            SQL = SQL + "Aliquota," + Chr(13)
            SQL = SQL + "Decreto ," + Chr(13)
            SQL = SQL + "IcmsBase," + Chr(13)
            SQL = SQL + "IcmsSt," + Chr(13)
            SQL = SQL + "IcmsIsento," + Chr(13)
            SQL = SQL + "IcmsOutras," + Chr(13)
            SQL = SQL + "IpiBase," + Chr(13)
            SQL = SQL + "IpiIsento," + Chr(13)
            SQL = SQL + "IpiOutras," + Chr(13)
            SQL = SQL + "IpiCredito )" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
            SQL = SQL + MSqlStr(TxtTipoMovimento) + "," + Chr(13)
            SQL = SQL + MSqlStr(TxtCfop) + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + AspTip + Decreto + AspTip + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + "," + Chr(13)
            SQL = SQL + MSqlStr("0") + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = " SELECT COUNT(*)  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp  "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            Set TblCons = Nothing
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(Total - Desconto) AS Total "
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " EstGemsItemTmp  "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Total = 0: If Not (IsNull(TblCons("Total"))) Then Total = TblCons("Total")
            Set TblCons = Nothing
            MascTip = "999999999999#,##": MascCpo = Total + 0.005: Mascara: TxtValorTotal = MascRet
            TotalValorContabil = MascRet
            TotalValorTotal = MascRet
        End If
        '************************************************************************************************************************
        If TxtTipoGems = "1" Or TxtTipoGems = "2" Then GoTo 10000
    End If
    '****************************************************************************************************************************
    '********************************************* DEVOLUCAO ********************************************************************
    '****************************************************************************************************************************
    If TxtTipoGems = "6" And (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " SUM(Total - Desconto) AS Total "
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp  "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Total = 0: If Not (IsNull(TblCons("Total"))) Then Total = TblCons("Total")
        Set TblCons = Nothing
        MascTip = "999999999999#,##": MascCpo = Total + 0.005: Mascara: TxtValorTotal = MascRet
        MascTip = "999999999999#,##": MascCpo = Total: Mascara: TxtValorContabil = MascRet
        TotalValorContabil = MascRet
        TotalValorTotal = MascRet
        GoTo 10000
    End If
    '****************************************************************************************************************************
    '********************************************* SOMENTE CREDITO DE ICMS ******************************************************
    '****************************************************************************************************************************
    Dim ST(999) As String
    Dim TpST(999) As String
    Dim Chave(999) As String
    Dim IcmsContabil(999) As Double
    Dim IcmsBase(999) As Double
    Dim IcmsSt(999)  As Double
    Dim IcmsIsento(999) As Double
    Dim IcmsOutras(999) As Double
    Dim IpiBase(999)  As Double
    Dim IpiIsento(999) As Double
    Dim IpiOutras(999)  As Double
    Dim IpiCredito(999) As Double
    Screen.MousePointer = vbHourglass
    If TxtDocumentoEspecie <> "CT" Then
        '************************************************************************************************************************
        '***************************************** GEMS SEM PRODUTO *************************************************************
        '************************************************************************************************************************
        SQL = " SELECT Count(*)  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            TxtContabilCalcular = ""
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(IcmsBase) AS IcmsBase,"
            SQL = SQL + " SUM(IcmsBase * Aliquota ) AS Icms"
            SQL = SQL + " FROM  EstGemsFiscaisTmp"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TotalBaseIcms = 0: If Not (IsNull(TblCons("IcmsBase"))) Then TotalBaseIcms = TblCons("IcmsBase")
            TotalIcms = 0: If Not (IsNull(TblCons("Icms"))) Then TotalIcms = Int(TblCons("Icms")) / 100
            '********************************************************************************************************************
            Set TblCons = Nothing
            MascTip = "999999999999#,##": MascCpo = TotalIcms + 0.005: Mascara: TxtIcms = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalBaseIcms: Mascara: TxtBaseIcms = MascRet
            '********************************************************************************************************************
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    If TxtTipoMovimento = "" Then TabNavegacao.Tab = 1: TxtTipoMovimento.SetFocus: GoTo 10000
    '****************************************************************************************************************************
    '********************************************* DESCONTO PROPORCIONAL ********************************************************
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Total) AS Total  " + Chr(13)
    SQL = SQL + " FROM  EstGemsItemTmp" + Chr(13)
    SQL = SQL + " WHERE DescontoRat =  " + MSqlStr("X")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalProd = 0: If Not IsNull(TblCons("Total")) Then TotalProd = TblCons("Total")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(Desconto) AS Desconto  " + Chr(13)
    SQL = SQL + " FROM  EstGemsItemTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalDesc = 0: If Not IsNull(TblCons("Desconto")) Then TotalDesc = TblCons("Desconto")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If TotalDesc <> 0 And TotalProd <> 0 Then
        SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
        SQL = SQL + " DescontoPer = " + AspTip + MStr(TotalDesc / TotalProd * 100) + AspTip + "," + Chr(13)
        SQL = SQL + " Desconto = TRUNC(Total * " + AspTip + MStr(TotalDesc / TotalProd * 100) + AspTip + ")/100 " + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " DescontoRat =  " + MSqlStr("X")
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
        SQL = SQL + " DescontoPer = " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " Desconto = " + MSqlStr("0") + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " DescontoRat IS NULL"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT Sum(Desconto) AS Desconto  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TotalDescDif = 0
        If Not IsNull(TblCons("Desconto")) Then
            TotalDescDif = MVal(TotalDesc) - MVal(TblCons("Desconto"))
        End If
        Set TblCons = Nothing
        If TotalDescDif <> 0 Then
            SQL = " SELECT Produto " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " EstGemsItemTmp" + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " DescontoRat =  " + MSqlStr("X")
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Desconto >= " + AspTip + MStr(TotalDescDif) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                ProdDesc = TblCons("Produto")
                Set TblCons = Nothing
                SQL = "UPDATE EstGemsItemTmp SET "
                SQL = SQL + " Desconto = Desconto + " + AspTip + MStr(TotalDescDif) + AspTip
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Produto =  " + AspTip + ProdDesc + AspTip
                AbreTabela.SqlSELECT (SQL)
            End If
        End If
    End If
    '****************************************************************************************************************************
    If TotalDesc <> 0 Then
        If TxtDescontoItem = "X" Then
            SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
            SQL = SQL + " DescontoRat =  " + MSqlStr("X")
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Desconto > " + MSqlStr("0")
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
            SQL = SQL + " DescontoRat = NULL "
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Desconto IS NOT NULL "
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        SQL = "UPDATE EstGemsItemTmp SET "
        SQL = SQL + " BaseIpi = Total + DespAces - Desconto ,"
        SQL = SQL + " BaseIcms = (Total + DespAces - Desconto) * (100-Reducao) / 100"
        AbreTabela.SqlSELECT (SQL)
        DisplayProduto
    End If
    '****************************************************************************************************************************
    If TxtFiscaisCalcular = "X" Or TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        SQL = "DELETE EstGemsFiscaisTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "5" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        TxtFiscaisCalcular = ""
        TxtCfop = "0000"
    End If
    On Error GoTo 0
    '****************************************************************************************************************************
    For A = 0 To 11
        TxtGridFiscais(A) = ""
    Next A
    If TipoFornecedorLivro = False Then
        TxtFiscaisCalcular = ""
        TxtCfop = "0000"
        GoTo 900
    End If
    '****************************************************************************************************************************
    '********************************************* ALGUMA PARCELA DO PAGAR MAIOR QUE 50 *****************************************
    '****************************************************************************************************************************
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsPagarTmp" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa >" + AspTip + "50" + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
        TxtFiscaisCalcular = ""
        TxtCfop = "0000"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If Not (TxtTipoGems = "1" Or TxtTipoGems = "6") Or PagarObrigatorio = False Then
        '************************************************************************************************************************
        '***************************************** PAGAR ************************************************************************
        '************************************************************************************************************************
        TxtPagarCalcular = ""
        '************************************************************************************************************************
        For A = 0 To 6
            TxtGridPagar(A) = ""
        Next A
        '************************************************************************************************************************
        SQL = "DELETE EstGemsPagarTmp " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    If TxtFreteNota = "X" And MVal(TxtSegFrete) <> 0 And TxtFiscaisCalcular = "X" Then
        '************************************************************************************************************************
        'FRETE
        '************************************************************************************************************************
        FreteAliquota = MVal(TxtFreteAliquota)
        DecretoFrete = "0026"
        If FreteAliquota = 0 Then
            FreteIcmsBase = 0
            FreteIcmsSt = 0
            FreteIcmsIsento = 0
            FreteIcmsOutras = TxtSegFrete
            FreteIpiBase = 0
            FreteIpiIsento = 0
            FreteIpiOutras = TxtSegFrete
            FreteIpiCredito = 0
        Else
            FreteIcmsBase = TxtSegFrete
            FreteIcmsSt = 0
            FreteIcmsIsento = 0
            FreteIcmsOutras = 0
            FreteIpiBase = 0
            FreteIpiIsento = 0
            FreteIpiOutras = TxtSegFrete
            FreteIpiCredito = 0
        End If
        If EmpresaBasica <= "50" Then
            TipoMovimentoFrete = TxtTipoMovimento
            If TxtDocumentoEspecie = "CT" Then
                AnaSituacaoTr = UCase(UCase("TR"))
                If (Left(TxtCfop, 1) = "1" Or Left(TxtCfop, 1) = "5") Then
                    AnaSituacaoFe = ""
                Else
                    AnaSituacaoFe = "X"
                End If
                SQL = "SELECT Codigo FROM CadTipoMovimento "
                SQL = SQL + " WHERE "
                SQL = SQL + " Vinculo <> Codigo"
                SQL = SQL + " AND "
                SQL = SQL + " Vinculo = " + MSqlStr(TxtTipoMovimento)
                SQL = SQL + " AND "
                SQL = SQL + " Situacao = " + MSqlStr(AnaSituacaoTr)
                SQL = SQL + " AND "
                If AnaSituacaoFe = "X" Then
                    SQL = SQL + " SituacaoFe = " + MSqlStr(AnaSituacaoFe)
                Else
                    SQL = SQL + " SituacaoFe IS NULL "
                End If
                SQL = SQL + " AND "
                SQL = SQL + " SituacaoFt = " + MSqlStr("X")
                Set TblConsTipoMovimento = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTipoMovimento.EOF) Then
                    TipoMovimentoFrete = TblConsTipoMovimento("Codigo")
                Else
                    TipoMovimentoFrete = TxtTipoMovimento
                End If
                Set TblConsTipoMovimento = Nothing
                '****************************************************************************************************************
                SQL = "INSERT INTO EstGemsFiscaisTmp (" + Chr(13)
                SQL = SQL + "Registro," + Chr(13)
                SQL = SQL + "TipoMovimento," + Chr(13)
                SQL = SQL + "Cfop," + Chr(13)
                SQL = SQL + "Aliquota," + Chr(13)
                SQL = SQL + "Decreto ," + Chr(13)
                SQL = SQL + "IcmsBase," + Chr(13)
                SQL = SQL + "IcmsSt," + Chr(13)
                SQL = SQL + "IcmsIsento," + Chr(13)
                SQL = SQL + "IcmsOutras," + Chr(13)
                SQL = SQL + "IpiBase," + Chr(13)
                SQL = SQL + "IpiIsento," + Chr(13)
                SQL = SQL + "IpiOutras," + Chr(13)
                SQL = SQL + "IpiCredito )" + Chr(13)
                SQL = SQL + "Values (" + Chr(13)
                SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
                SQL = SQL + AspTip + TipoMovimentoFrete + AspTip + "," + Chr(13)
                If TipoOracle = "INDUSTRIA" Then
                    SQL = SQL + AspTip + Left(TxtCfop, 1) + "352" + AspTip + "," + Chr(13)
                Else
                    SQL = SQL + AspTip + Left(TxtCfop, 1) + "353" + AspTip + "," + Chr(13)
                End If
                MascTip = "99#.###": MascCpo = FreteAliquota: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                SQL = SQL + AspTip + DecretoFrete + AspTip + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = FreteIcmsBase: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = FreteIcmsSt: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = FreteIcmsIsento: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = FreteIcmsOutras: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = FreteIpiBase: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = FreteIpiIsento: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = FreteIpiOutras: Mascara
                SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                MascTip = "9999999#.##": MascCpo = IFreteIpiCredito: Mascara
                SQL = SQL + MSqlStr(MascRet) + ")"
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                If MVal(TxtPautaFiscal) <> 0 And MVal(TxtBaseIcms) <> 0 Then
                    Pauta = MVal(TxtPautaFiscal) - MVal(TxtBaseIcms)
                Else
                    Pauta = 0
                End If
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
        End If
    End If
    '****************************************************************************************************************************
    '****************************** DESPESAS ACESSÓRIAS ,FINANCEIRAS E OUTRAS  **************************************************
    '****************************************************************************************************************************
    If MVal(TxtDespDiversas) <> 0 Then
        SQL = "INSERT INTO EstGemsFiscaisTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Aliquota," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IcmsBase," + Chr(13)
        SQL = SQL + "IcmsSt," + Chr(13)
        SQL = SQL + "IcmsIsento," + Chr(13)
        SQL = SQL + "IcmsOutras," + Chr(13)
        SQL = SQL + "IpiBase," + Chr(13)
        SQL = SQL + "IpiIsento," + Chr(13)
        SQL = SQL + "IpiOutras," + Chr(13)
        SQL = SQL + "IpiCredito )" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                 'Registro
        SQL = SQL + MSqlStr(TxtTipoMovimento) + "," + Chr(13)            'TipoMovimento
        SQL = SQL + MSqlStr(TxtCfop) + "," + Chr(13)                     'Cfop
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'Aliquota
        SQL = SQL + MSqlStr("0026") + "," + Chr(13)                      'Decreto
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsBase
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsSt
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsIsento
        SQL = SQL + MSqlNum(TxtDespDiversas) + "," + Chr(13)             'IcmsOutras
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiBase
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiIsento
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiOutras
        SQL = SQL + MSqlNum(0) + ")"                                     'IpiCredito
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '****************************** DESPESAS ACESSÓRIAS ,FINANCEIRAS E OUTRAS TRIBUTADAS ****************************************
    '****************************************************************************************************************************
    If MVal(TxtDespDiversasTr) <> 0 Then
        SQL = "INSERT INTO EstGemsFiscaisTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Aliquota," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IcmsBase," + Chr(13)
        SQL = SQL + "IcmsSt," + Chr(13)
        SQL = SQL + "IcmsIsento," + Chr(13)
        SQL = SQL + "IcmsOutras," + Chr(13)
        SQL = SQL + "IpiBase," + Chr(13)
        SQL = SQL + "IpiIsento," + Chr(13)
        SQL = SQL + "IpiOutras," + Chr(13)
        SQL = SQL + "IpiCredito )" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                 'Registro
        SQL = SQL + MSqlStr(TxtTipoMovimento) + "," + Chr(13)            'TipoMovimento
        SQL = SQL + MSqlStr(TxtCfop) + "," + Chr(13)                     'Cfop
        SQL = SQL + MSqlNum(18) + "," + Chr(13)                          'Aliquota
        SQL = SQL + MSqlStr("0126") + "," + Chr(13)                      'Decreto
        SQL = SQL + MSqlNum(TxtDespDiversasTr) + "," + Chr(13)           'IcmsBase
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsSt
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsIsento
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsOutras
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiBase
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiIsento
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiOutras
        SQL = SQL + MSqlNum(0) + ")"                                     'IpiCredito
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '****************************** FORNECEDOR SIMPLES NACIONAL *****************************************************************
    '****************************************************************************************************************************
    If (TipoFornecedorSimples = "N" Or TipoEmpresa = "M") And MVal(TxtIcmsStProd) <> 0 Then
        SQL = "INSERT INTO EstGemsFiscaisTmp (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "TipoMovimento," + Chr(13)
        SQL = SQL + "Cfop," + Chr(13)
        SQL = SQL + "Aliquota," + Chr(13)
        SQL = SQL + "Decreto," + Chr(13)
        SQL = SQL + "IcmsBase," + Chr(13)
        SQL = SQL + "IcmsSt," + Chr(13)
        SQL = SQL + "IcmsIsento," + Chr(13)
        SQL = SQL + "IcmsOutras," + Chr(13)
        SQL = SQL + "IpiBase," + Chr(13)
        SQL = SQL + "IpiIsento," + Chr(13)
        SQL = SQL + "IpiOutras," + Chr(13)
        SQL = SQL + "IpiCredito )" + Chr(13)
        SQL = SQL + "Values (" + Chr(13)
        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)                 'Registro
        SQL = SQL + MSqlStr(TxtTipoMovimento) + "," + Chr(13)            'TipoMovimento
        SQL = SQL + MSqlStr(Left(TxtCfop, 1) + "403") + "," + Chr(13)    'Cfop
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'Aliquota
        SQL = SQL + MSqlStr("0199") + "," + Chr(13)                      'Decreto
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsBase
        SQL = SQL + MSqlNum((TxtIcmsStProd)) + "," + Chr(13)             'IcmsSt
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsIsento
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IcmsOutras
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiBase
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiIsento
        SQL = SQL + MSqlNum(0) + "," + Chr(13)                           'IpiOutras
        SQL = SQL + MSqlNum(0) + ")"                                     'IpiCredito
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    '********************************************* GEMS SEM PRODUTO *************************************************************
    '****************************************************************************************************************************
    If TxtDocumentoEspecie = "CT" Then GoTo 1000
    SQL = " SELECT Count(*)  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItemTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) = 0 Then
        Set TblCons = Nothing
        '************************************************************************************************************************
        '***************************************** DESPESAS EM OUTRAS ***********************************************************
        '************************************************************************************************************************
        If MVal(TxtValorContabil) = 0 Then
            GoTo 10000
        Else
            For A = 0 To 999
                Chave(A) = ""
                IcmsContabil(A) = 0
                IcmsBase(A) = 0
                IcmsSt(A) = 0
                IcmsIsento(A) = 0
                IcmsOutras(A) = 0
                IpiBase(A) = 0
                IpiIsento(A) = 0
                IpiOutras(A) = 0
                IpiCredito(A) = 0
            Next A
            SQL = "SELECT Decreto FROM CadTipoMovimento "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TxtTipoMovimento)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (IsNull(TblCons("Decreto"))) And MVal(TblCons("Decreto")) <> 0 Then
                ChaveDecreto = TblCons("Decreto") + "-" + Right(LblDocumentoEmitenteDescricao, 2) + "-" + TxtCfop
                SQL = " SELECT * FROM LivDepartamento "
                SQL = SQL + " WHERE "
                SQL = SQL + " Chave = " + MSqlStr(ChaveDecreto)
                Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                If TblConsDecreto.EOF Then
                    Ms = MCenterSt("Departamentos Fiscais/Decretos", 45) + Chr(13) + Chr(13)
                    Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                    Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13)
                    MsgBox Ms, vbCritical, "Atenção !!!"
                    Chave(0) = TxtTipoMovimento + " " + TxtCfop + " " + "00" + " " + TblCons("Decreto") + " IS"
                Else
                    MascTip = "##": MascCpo = TblConsDecreto("IcmsAliquota"): Mascara
                    Chave(0) = TxtTipoMovimento + " " + TxtCfop + " " + MascRet + " " + TblCons("Decreto") + " " + TblConsDecreto("IcmsSituacao")
                    Set TblCons = Nothing
                    If TipoFornecedor = "97" Or TipoFornecedor = "98" Or CreditoIcms = "" Then
                        If TipoFornecedor = "97" Then
                            IcmsSt(0) = 0
                            IcmsContabil(0) = MVal(TxtValorContabil)
                            IcmsBase(0) = 0
                            IcmsSt(0) = 0
                            IcmsIsento(0) = 0
                            IcmsOutras(0) = MVal(TxtValorContabil)
                        End If
                        If TipoFornecedor = "98" Or CreditoIcms = "" Then
                            IcmsSt(0) = 0
                            IcmsContabil(0) = MVal(TxtValorContabil)
                            IcmsBase(0) = 0
                            IcmsSt(0) = 0
                            IcmsIsento(0) = MVal(TxtValorContabil)
                            IcmsOutras(0) = 0
                        End If
                    Else
                        IcmsSt(0) = 0
                        IcmsContabil(0) = MVal(TxtValorContabil)
                        If TblConsDecreto("IcmsSituacao") = UCase("TR") Then IcmsBase(0) = MVal(TxtValorContabil) Else IcmsBase(0) = 0
                        If TblConsDecreto("IcmsSituacao") = "ST" Then IcmsSt(0) = MVal(TxtValorContabil) Else IcmsSt(0) = 0
                        If TblConsDecreto("IcmsSituacao") = "IS" Then IcmsIsento(0) = MVal(TxtValorContabil) Else IcmsIsento(0) = 0
                        If TblConsDecreto("IcmsSituacao") = "OU" Then IcmsOutras(0) = MVal(TxtValorContabil) Else IcmsOutras(0) = 0
                    End If
                End If
                Set TblConsDecreto = Nothing
            Else
                Chave(0) = TxtTipoMovimento + " " + TxtCfop + " " + "00" + " " + "0000" + " "
                Set TblCons = Nothing
                IcmsSt(0) = 0
                IcmsContabil(0) = MVal(TxtValorContabil)
                IcmsBase(0) = 0
                IcmsSt(0) = 0
                If TipoFornecedor = "97" Or TipoFornecedor = "98" Or CreditoIcms = "" Then
                    If TipoFornecedor = "97" Then
                        IcmsOutras(0) = MVal(TxtValorContabil)
                        Chave(0) = Chave(0) + "OU"
                    End If
                    If TipoFornecedor = "98" Or CreditoIcms = "" Then
                        IcmsIsento(0) = MVal(TxtValorContabil)
                        Chave(0) = Chave(0) + "IS"
                    End If
                Else
                    IcmsOutras(0) = MVal(TxtValorContabil)
                    If TipoOracle = "INDUSTRIA" Then
                        If Right(TxtCfop, 3) = "124" Or Right(TxtCfop, 3) = "902" Then
                            IcmsIsento(0) = MVal(TxtValorContabil)
                            IcmsOutras(0) = 0
                            IpiIsento(0) = MVal(TxtValorContabil)
                            IpiOutras(0) = 0
                        Else
                            IpiOutras(0) = MVal(TxtValorContabil)
                            IpiIsento(0) = 0
                        End If
                    End If
                    Chave(0) = Chave(0) + "OU"
                End If
            End If
            IpiBase(0) = MVal(TxtBaseIpi)
            If TipoOracle <> "INDUSTRIA" Then
                IpiIsento(0) = 0
                IpiOutras(0) = 0
            End If
            IpiCredito(0) = MVal(TxtIpi)
            GoTo 600
        End If
    End If
    Set TblCons = Nothing
    Percentual = 1
    If TxtTipoGems = "1" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Then
        SQL = " SELECT Sum(Valor) AS VlrNormal" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsPagarTmp" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa <= " + AspTip + "50" + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        VlrNormal = MVal(TblCons("VlrNormal"))
        Set TblCons = Nothing
        SQL = " SELECT Sum(Valor) AS Especial" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsPagarTmp" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Empresa >  " + AspTip + "50" + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Especial = MVal(TblCons("Especial"))
        Set TblCons = Nothing
        If Not IsNull(VlrNormal) And Not IsNull(Especial) Then
            If (VlrNormal + Especial) <> 0 Then Percentual = VlrNormal / (VlrNormal + Especial)
        End If
    End If
    If TxtTipoGems = "3" Or TxtTipoGems = "4" Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        SQL = " SELECT Sum(Total) AS Total " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Total = 0
        If Not (IsNull(TblCons("Total"))) Then
            Total = TblCons("Total")
        End If
        TotalValorContabil = Total
        TotalValorTotal = Total
        TotalIpi = 0
        TotalIcms = 0
        TotalIcmsST = 0
        TotalSegFrete = 0
        TotalDespAces = 0
        TotalDesconto = 0
        TotalBaseIpi = 0
        TotalBaseIcms = 0
        GoTo 1000
    End If
    '****************************************************************************************************************************
    If TxtCfop <> "0000" And TxtFiscaisCalcular = "X" And TxtTipoGems <> "5" Then
        For A = 0 To 999
            ST(A) = ""
            TpST(A) = ""
            Chave(A) = ""
            IcmsContabil(A) = 0
            IcmsBase(A) = 0
            IcmsSt(A) = 0
            IcmsIsento(A) = 0
            IcmsOutras(A) = 0
            IpiBase(A) = 0
            IpiIsento(A) = 0
            IpiOutras(A) = 0
            IpiCredito(A) = 0
        Next A
    End If
    '****************************************************************************************************************************
    TotalIpi = 0
    TotalIcms = 0
    TotalSegFrete = 0
    TotalDespAces = 0
    TotalDesconto = 0
    TotalBaseIpi = 0
    TotalBaseIcms = 0
    TotalValorContabil = 0
    TotalValorTotal = 0
    '****************************************************************************************************************************
    SQL = "UPDATE EstGemsItemTmp SET "
    SQL = SQL + " BaseIcms = TRUNC(BaseIcms * 100 + .5) /100 ,"
    SQL = SQL + " BaseIpi = TRUNC(BaseIpi * 100 + .5) /100 "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Produto AS " + DBGridProduto.Columns(0).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Embalagem AS " + DBGridProduto.Columns(3).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Quantidade AS " + DBGridProduto.Columns(4).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Total AS " + DBGridProduto.Columns(5).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Icms AS " + DBGridProduto.Columns(6).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.SegFrete AS " + DBGridProduto.Columns(7).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.DespAces AS " + DBGridProduto.Columns(8).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.DescontoRat AS " + DBGridProduto.Columns(9).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.DescontoPer AS " + DBGridProduto.Columns(10).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Desconto AS " + DBGridProduto.Columns(11).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Ipi AS " + DBGridProduto.Columns(12).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseIpi AS " + DBGridProduto.Columns(13).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseIcms AS " + DBGridProduto.Columns(14).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Reducao AS " + DBGridProduto.Columns(15).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Cfop AS " + DBGridProduto.Columns(16).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Cst AS " + DBGridProduto.Columns(17).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseSt AS " + DBGridProduto.Columns(18).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.ValorsT AS " + DBGridProduto.Columns(19).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.BaseIcmsSt AS " + DBGridProduto.Columns(20).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.ValorIcmsSt AS " + DBGridProduto.Columns(21).DataField + " ," + Chr(13)
    SQL = SQL + " EstGemsItemTmp.Custo AS " + DBGridProduto.Columns(22).DataField + "  " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGemsItemTmp"
    SQL = SQL + " ORDER BY EstGemsItemTmp.Sequencia, EstGemsItemTmp.Produto "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    AccAplicacao = False
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        TotalProdutos = 0
        TotalDespAces = 0
        While Not (TblCons.EOF)
            Total = 0: If Not (IsNull(TblCons("Total"))) Then Total = TblCons("Total")
            TotalDesconto = TotalDesconto + TblCons("Desconto")
            TotalProdutos = TotalProdutos + MVal(Total)
            TotalValorTotal = TotalValorTotal + Total + TblCons("Ipi") + TblCons("DespAces") - TblCons("Desconto")
            TotalDespAces = TotalDespAces + TblCons("DespAces")
            TblCons.MoveNext
        Wend
        '************************************************************************************************************************
        If MVal(TxtDespAcesAliquota) = 0 And (TotalProdutos - TotalDesconto) <> 0 Then
            PerDespAces = 1 + (TotalDespAces / (TotalProdutos - TotalDesconto))
        Else
            PerDespAces = 1
        End If
        If TxtDespAcesItem <> "" Then PerDespAces = 1
        '************************************************************************************************************************
        TotalDespAces = 0
        '************************************************************************************************************************
        If TotalProdutos <> 0 Then
            PercentualDesc = 1 - (TotalDesconto / TotalProdutos)
        Else
            PercentualDesc = 1
        End If
        '************************************************************************************************************************
        TblCons.MoveFirst
        TotalIcms = 0
        TotalIcmsStPer = 0
        TotalBaseIcms = 0
        TotalIpi = 0
        While Not (TblCons.EOF)
            Total = 0: If Not (IsNull(TblCons("Total"))) Then Total = TblCons("Total")
            TotalIpi = TotalIpi + TblCons("Ipi")
            '********************************************************************************************************************
            If TblCons("BaseIcms") > 0 Then
                TotalIcms = TotalIcms + TblCons("BaseIcms") * TblCons("Icms") / 100
                TotalBaseIcms = TotalBaseIcms + TblCons("BaseIcms")
            End If
            '********************************************************************************************************************
            TotalSegFrete = TotalSegFrete + TblCons("SegFrete")
            TotalDespAces = TotalDespAces + TblCons("DespAces")
            If TblCons("Ipi") > 0 Then
                TotalBaseIpi = TotalBaseIpi + Total - TblCons("Desconto") + TblCons("DespAces")
            End If
            TotalValorContabil = TotalValorContabil + Total + TblCons("DespAces") - TblCons("Desconto")
            TotalValorContabil = TotalValorContabil + TblCons("Ipi")
            '********************************************************************************************************************
            If TxtFreteNota = "X" Then
                TotalValorTotal = TotalValorTotal + TblCons("SegFrete")
                TotalValorContabil = TotalValorContabil + TblCons("SegFrete")
                TotalBaseIcms = TotalBaseIcms + TblCons("SegFrete")
                TotalIcms = TotalIcms + TblCons("SegFrete") * MVal(TxtFreteAliquota) / 100
            End If
            '********************************************************************************************************************
            If TxtFiscaisCalcular = "X" And TxtEmpresa <= "50" And TxtTipoGems <> "5" Then
                 If ChkIcms.Value = 1 Then
                    Aliquota = MFormat(TblCons("Icms"), "##")
                 Else
                    Aliquota = MFormat(0, "##")
                 End If
                '****************************************************************************************************************
                ChaveDecreto = Vinculo_Departamento(TblCons("Produto"), TxtDocumentoData, Right(LblDocumentoEmitenteDescricao, 2), TxtCfop, True)
                '****************************************************************************************************************
                Decreto = Left(ChaveDecreto, 4)
                '****************************************************************************************************************
                If ChaveDecreto = "" Then
                   Exit Sub
                End If
                '****************************************************************************************************************
                If ChkIcms.Value = 1 Then
                    SQL = " SELECT IcmsSituacao FROM LivDepartamento " + Chr(13)
                    SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                    Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                    AnaSituacaoTr = TblConsDecreto("IcmsSituacao")
                    Set TblConsDecreto = Nothing
                Else
                    AnaSituacaoTr = "OU"
                End If
                '****************************************************************************************************************
                ChaveDecreto = Vinculo_Departamento(TblCons("Produto"), TxtDocumentoData, Right(LblDocumentoEmitenteDescricao, 2), TxtCfop)
                '****************************************************************************************************************
                '********************************* ANALISANDO SITUACAO PRA TIPO VINCULADO ***************************************
                '****************************************************************************************************************
                If AnaSituacaoTr <> "ST" Then
                    If (Aliquota = 0 Or TipoFornecedor = "97") And AnaSituacaoTr <> "IS" Then
                        AnaSituacaoTr = UCase("OU")
                    End If
                    If (Aliquota = 0 Or TipoFornecedor = "98" Or CreditoIcms = "") And AnaSituacaoTr <> "OU" Then
                        AnaSituacaoTr = UCase("IS")
                    End If
                    If Aliquota = 0 And TipoFornecedor <> "98" And AnaSituacaoTr = UCase(UCase("TR")) Then
                        AnaSituacaoTr = UCase("OU")
                    End If
                End If
                If (Left(TxtCfop, 1) = "1" Or Left(TxtCfop, 1) = "5") Then
                    AnaSituacaoFe = ""
                Else
                    AnaSituacaoFe = "X"
                End If
                '****************************************************************************************************************
                If Not (TipoFornecedor = "97" Or TipoFornecedor = "98" Or CreditoIcms = "") Then
                    If (Left(TxtCfop, 1) = "1" Or Left(TxtCfop, 1) = "5") And AnaSituacaoTr = UCase("ST") Then
                        ChaveDecreto = Decreto + "-" + Right(LblDocumentoEmitenteDescricao, 2) + "-" + Left(TxtCfop, 1) + Right(CfopSt, 3)
                        AnaSituacaoTr = UCase("ST")
                    End If
                    If Not ((Left(TxtCfop, 1) = "1" Or Left(TxtCfop, 1) = "5")) And AnaSituacaoTr = UCase("ST") Then
                        ChaveDecreto = Decreto + "-" + Right(LblDocumentoEmitenteDescricao, 2) + "-" + Left(TxtCfop, 1) + Right(CfopSt, 3)
                        AnaSituacaoTr = UCase("ST")
                    End If
                    '************************************************************************************************************
                End If
                Set TblConsPro = Nothing
                '****************************************************************************************************************
                'AJUSTAR FISCAIS
                '****************************************************************************************************************
                SQL = " SELECT * FROM LivDepartamento " + Chr(13)
                SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
                Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                If TblConsDecreto.EOF Then
                    Ms = MCenterSt("Departamentos Fiscais/Decretos", 45) + Chr(13) + Chr(13)
                    Ms = Ms + MCenterSt("Não Cadastrado", 50) + Chr(13) + Chr(13)
                    Ms = Ms + MCenterSt("CHAVE : " + ChaveDecreto, 50) + Chr(13) + Chr(13)
                    Ms = Ms + MCenterSt(TblCons("Produto") + "-" + NomePro, 45) + Chr(13) + Chr(13)
                    Ms = Ms + MMsn("FORNECEDOR:" + TxtDocumentoEmitente + " " + LblDocumentoEmitenteDescricao, 1) + Chr(13) + Chr(13)
                    Ms = Ms + "Realmente o Fornecedor "
                    If ChkIcms.Value = 0 Then
                        Ms = Ms + " NÃO DÁ CRÉDITO DE ICMS"
                    Else
                        Ms = Ms + " DÁ CRÉDITO DE ICMS"
                    End If
                    If AjustarFiscaisOk = False Then
                       MsgBox Ms, vbCritical, "Atenção !!!"
                    End If
                    GoTo 500
                Else
                    SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
                    SQL = SQL + " Decreto = " + MSqlStr(Decreto) + Chr(13)
                    SQL = SQL + " WHERE Produto =  " + MSqlStr(TblCons("Produto")) + Chr(13)
                    SQL = SQL + " AND   NVL(Decreto,'   ') <> " + MSqlStr(Decreto)
                    AbreTabela.SqlSELECT (SQL)
                    '****************************************************************************************************************
                    If AjustarFiscaisOk = True Then
                        SQL = "UPDATE EstGemsItemTmp SET " + Chr(13)
                        SQL = SQL + " Icms = " + AspTip + MStr(TblConsDecreto("IcmsAliquota")) + AspTip + ",": MascTip = "##": MascCpo = TblConsDecreto("IcmsAliquota"): Mascara: Aliquota = MascRet + Chr(13)
                        SQL = SQL + " BaseIcms = (Total + DescAcess - Desconto) *  " + AspTip + MStr(TblConsDecreto("IcmsBase") / 100) + AspTip + "," + Chr(13)
                        SQL = SQL + " Reducao = " + AspTip + MStr(100 - MVal(TblConsDecreto("IcmsBase"))) + AspTip + Chr(13)
                        SQL = SQL + " WHERE Produto =  " + MSqlStr(TblCons("Produto"))
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
                '****************************************************************************************************************
                TipoMovimento = TblConsDecreto("TipoMovimento")
                IcmsSituacao = TblConsDecreto("IcmsSituacao")
                IpiSituacao = TblConsDecreto("IpiSituacao")
                Set TblConsDecreto = Nothing
                '****************************************************************************************************************
                If TipoFornecedor = "97" And IcmsSituacao <> "IS" Then IcmsSituacao = "OU"
                If TipoFornecedor = "98" Or CreditoIcms = "" And IcmsSituacao <> "OU" Then IcmsSituacao = "IS"
                '****************************************************************************************************************
                If IsNull(TipoMovimento) Then TipoMovimento = TxtTipoMovimento
                If Val(TipoMovimento) = 0 Then TipoMovimento = TxtTipoMovimento
                '****************************************************************************************************************
                SQL = "SELECT Cfop , CfopSt FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TipoMovimento)
                Set TblConsTipoMovimento = AbreTabela.SqlSELECT(SQL)
                Cfop = Left(TxtCfop, 1) + Mid(TblConsTipoMovimento("Cfop"), 2)
                If IcmsSituacao = "ST" Then Cfop = Left(TxtCfop, 1) + TblConsTipoMovimento("CfopSt")
                Set TblConsTipoMovimento = Nothing
                '****************************************************************************************************************
                If IsNull(Cfop) Then Cfop = TxtCfop
                If Val(Cfop) = 0 Then Cfop = TxtCfop
                If TxtEmpresa > "50" Then Cfop = "0000"
                If TxtFreteNota = "X" Then
                    '************************************************************************************************************
                    SQL = "SELECT Codigo FROM CadTipoMovimento " + Chr(13)
                    SQL = SQL + " WHERE Vinculo <> Codigo" + Chr(13)
                    SQL = SQL + " AND   Vinculo = " + MSqlStr(TipoMovimento) + Chr(13)
                    SQL = SQL + " AND   Situacao = " + MSqlStr(AnaSituacaoTr) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    If AnaSituacaoFe = "X" Then
                        SQL = SQL + " SituacaoFe = " + MSqlStr(AnaSituacaoFe) + Chr(13)
                    Else
                        SQL = SQL + " SituacaoFe IS NULL " + Chr(13)
                    End If
                    SQL = SQL + " AND   SituacaoFt = " + MSqlStr("X")
                    Set TblConsTipoMovimento = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsTipoMovimento.EOF) Then
                        TipoMovimentoFrete = TblConsTipoMovimento("Codigo")
                    Else
                        TipoMovimentoFrete = TipoMovimento
                    End If
                    Set TblConsTipoMovimento = Nothing
                    '************************************************************************************************************
                    If TipoOracle = "INDUSTRIA" Then
                        CfopFrete = Left(TxtCfop, 1) + "352"
                    Else
                        CfopFrete = Left(TxtCfop, 1) + "353"
                    End If
                    DecretoFrete = "0026"
                    '************************************************************************************************************
                    If TxtDocumentoEspecie <> "CT" Then
                        CfopFrete = TxtCfop
                        SQL = "SELECT Produto,Icms FROM EstGemsItemTmp ORDER BY Icms DESC "
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsMax.EOF) Then
                            SQL = "SELECT Decreto FROM CadProduto WHERE Codigo = " + AspTip + TblConsMax("Produto") + AspTip
                            Set TblConsMaxDecr = AbreTabela.SqlSELECT(SQL)
                            AliquotaFrete = TblConsMax("Icms")
                            DecretoFrete = TblConsMaxDecr("Decreto")
                            Set TblConsMaxDecr = Nothing
                        Else
                            DecretoFrete = "0026"
                        End If
                        Set TblConsMax = Nothing
                    End If
                    '************************************************************************************************************
                    PosChave = 0
                    If MVal(TxtFreteAliquota) <> 0 Then IcmsSituacaoFrete = UCase("TR") Else IcmsSituacaoFrete = "OU"
                    MascTip = "##": MascCpo = TxtFreteAliquota: Mascara: AliquotaFrete = MascRet
                    For PosChave = 1 To 999
                        If Chave(PosChave) = "" Then
                            Chave(PosChave) = TipoMovimentoFrete + " " + CfopFrete + " " + AliquotaFrete + " " + DecretoFrete + " " + IcmsSituacaoFrete
                            Exit For
                        End If
                        If Chave(PosChave) = TipoMovimentoFrete + " " + CfopFrete + " " + AliquotaFrete + " " + DecretoFrete + " " + IcmsSituacaoFrete Then Exit For
                    Next PosChave
                    If IcmsSituacaoFrete = UCase("TR") Then IcmsBase(PosChave) = IcmsBase(PosChave) + TblCons("SegFrete")
                    IcmsContabil(PosChave) = IcmsContabil(PosChave) + TblCons("SegFrete")
                    If IpiSituacao = "ST" Then
                        IpiIsento(PosChave) = IpiIsento(PosChave) + TblCons("SegFrete")
                    End If
                    If IpiSituacao = "IS" Then
                        IpiIsento(PosChave) = IpiIsento(PosChave) + TblCons("SegFrete")
                    End If
                    If IpiSituacao = "OU" Then
                        IpiOutras(PosChave) = IpiOutras(PosChave) + TblCons("SegFrete")
                    End If
                End If
                '****************************************************************************************************************
                If TipoFornecedor = "98" Or CreditoIcms = "" And (TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") Then IcmsSituacao = "IS"
                '****************************************************************************************************************
                If ChkIcms.Value = 0 Then IcmsSituacao = "OU"
                '****************************************************************************************************************
                If MVal(TxtDespAcesAliquota) <> 0 And TblCons("BaseIcms") > 0 Then
                    If MVal(TxtDespAcesAliquota) <> MVal(TxtFreteAliquota) Then
                       '********************************************************************************************************
                        For PosChave = 1 To 999
                            If Chave(PosChave) = "" Then
                                Chave(PosChave) = TipoMovimento + " " + Cfop + " " + TxtDespAcesAliquota + " " + Decreto + " " + IcmsSituacao
                                Exit For
                            End If
                            If Chave(PosChave) = TipoMovimento + " " + Cfop + " " + TxtDespAcesAliquota + " " + Decreto + " " + IcmsSituacao Then Exit For
                        Next PosChave
                        '********************************************************************************************************
                    End If
                    IcmsBase(PosChave) = IcmsBase(PosChave) + TblCons("DespAces")
                    IcmsContabil(PosChave) = IcmsContabil(PosChave) + TblCons("DespAces")
                    If IpiSituacao = "ST" Then
                        IpiIsento(PosChave) = IpiIsento(PosChave) + TblCons("DespAces")
                    End If
                    If IpiSituacao = "IS" Then
                        IpiIsento(PosChave) = IpiIsento(PosChave) + TblCons("DespAces")
                    End If
                    If IpiSituacao = "OU" Then
                        IpiOutras(PosChave) = IpiOutras(PosChave) + TblCons("DespAces")
                    End If
                End If
                '****************************************************************************************************************
                SQL = "SELECT Codigo ,Cfop FROM CadTipoMovimento " + Chr(13)
                SQL = SQL + " WHERE Vinculo <> Codigo" + Chr(13)
                SQL = SQL + " AND   Vinculo = " + MSqlStr(TipoMovimento) + Chr(13)
                If Not (AnaSituacaoTr = UCase("OU") Or AnaSituacaoTr = UCase("DF") Or AnaSituacaoTr = UCase("RI") Or AnaSituacaoTr = UCase("RO")) Then
                    SQL = SQL + " AND  Situacao = " + MSqlStr(AnaSituacaoTr) + Chr(13)
                Else
                    SQL = SQL + " AND  Situacao = " + MSqlStr(UCase("TR")) + Chr(13)
                End If
                If AnaSituacaoFe = "X" Then
                    SQL = SQL + " AND SituacaoFe = " + MSqlStr(AnaSituacaoFe) + Chr(13)
                Else
                    SQL = SQL + " AND SituacaoFe IS NULL " + Chr(13)
                End If
                SQL = SQL + " AND   SituacaoFt IS NULL "
                Set TblConsTipoMovimento = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTipoMovimento.EOF) Then
                    TipoMovimentoProduto = TblConsTipoMovimento("Codigo")
                    Cfop = Left(Cfop, 1) + Mid(TblConsTipoMovimento("Cfop"), 2, 3)
                Else
                    TipoMovimentoProduto = TipoMovimento
                End If
                Set TblConsTipoMovimento = Nothing
                '****************************************************************************************************************
                '***************************** TRANSFORMANDO CFOP PARA X403******************************************************
                '****************************************************************************************************************
                If IcmsSituacao = "OU" And MVal(Aliquota) = 0 And Right(Cfop, 3) = "102" Then
                    SQL = "SELECT Situacao FROM CadProduto WHERE Codigo = " + MSqlStr(TblCons("Produto"))
                    Set TblConsSt = AbreTabela.SqlSELECT(SQL)
                    If TblConsSt("Situacao") = "010" Or TblConsSt("Situacao") = "030" Or TblConsSt("Situacao") = "060" Or TblConsSt("Situacao") = "070" Then
                        Cfop = Left(Cfop, 1) + "403"
                    End If
                    Set TblConsSt = Nothing
                End If
                '****************************************************************************************************************
                For PosChave = 1 To 999
                    If Chave(PosChave) = "" Then
                        Chave(PosChave) = TipoMovimentoProduto + " " + Cfop + " " + Aliquota + " " + Decreto + " " + IcmsSituacao
                        Exit For
                    End If
                    If Chave(PosChave) = TipoMovimentoProduto + " " + Cfop + " " + Aliquota + " " + Decreto + " " + IcmsSituacao Then Exit For
                Next PosChave
                '****************************************************************************************************************
                If Not (IsNull(IcmsSituacao)) Then TpST(PosChave) = IcmsSituacao
                IcmsContabil(PosChave) = IcmsContabil(PosChave) + Total + TblCons("Ipi")
                If ChkIcms.Value = 1 Then
                    IcmsBase(PosChave) = IcmsBase(PosChave) + TblCons("BaseIcms")
                End If
                IpiBase(PosChave) = IpiBase(PosChave) + TblCons("BaseIpi")
                If IcmsSituacao = "ST" Then
                    IcmsSt(PosChave) = IcmsSt(PosChave) + TblCons("Total") + TblCons("DespAces") - TblCons("Desconto")
                    IcmsOutras(PosChave) = IcmsOutras(PosChave) + TblCons("Total") + TblCons("DespAces") - TblCons("Desconto")
                    IcmsBase(PosChave) = IcmsBase(PosChave) - (TblCons("Total") + TblCons("DespAces") - TblCons("Desconto"))
                    If IcmsBase(PosChave) < 0 Then IcmsBase(PosChave) = 0
                    TotalIcmsStPer = TotalIcmsStPer + TblCons("Total") + TblCons("DespAces") - TblCons("Desconto")
                End If
                If IcmsSituacao = "IS" Then
                    IcmsIsento(PosChave) = IcmsIsento(PosChave) + Total + TblCons("DespAces") - TblCons("Desconto")
                    If TxtFreteNota = "X" Then IcmsIsento(PosChave) = IcmsIsento(PosChave) + TblCons("SegFrete")
                End If
                If IcmsSituacao = "OU" Or IcmsSituacao = "DF" Then
                    IcmsOutras(PosChave) = IcmsOutras(PosChave) + Total + TblCons("DespAces") - TblCons("Desconto")
                    If TxtFreteNota = "X" Then IcmsOutras(PosChave) = IcmsOutras(PosChave) + TblCons("SegFrete")
                End If
                If IcmsSituacao = "RI" Then
                    IcmsIsento(PosChave) = IcmsIsento(PosChave) + Total - TblCons("BaseIcms") + TblCons("DespAces") - TblCons("Desconto")
                End If
                If IcmsSituacao = "RO" Then
                    IcmsOutras(PosChave) = IcmsOutras(PosChave) + Total + TblCons("DespAces") - TblCons("BaseIcms") - TblCons("Desconto")
                End If
                '****************************************************************************************************************
                If IpiSituacao = "ST" Then
                    IpiIsento(PosChave) = IpiIsento(PosChave) + Total
                End If
                If IpiSituacao = "IS" Then
                    IpiIsento(PosChave) = IpiIsento(PosChave) + Total
                    If TblCons("BaseIpi") = 0 Then IpiIsento(PosChave) = IpiIsento(PosChave) + TblCons("Ipi")
                    If TipoOracle = "INDUSTRIA" Then
                        IpiIsento(PosChave) = IpiIsento(PosChave) + TblCons("DespAces") - TblCons("Desconto")
                    End If
                End If
                If IpiSituacao = "OU" Then
                    IpiOutras(PosChave) = IpiOutras(PosChave) + Total
                    If TipoOracle = "INDUSTRIA" Then
                        IpiOutras(PosChave) = IpiOutras(PosChave) + TblCons("DespAces") - TblCons("Desconto")
                    End If
                    If TblCons("BaseIpi") = 0 Then IpiOutras(PosChave) = IpiOutras(PosChave) + TblCons("Ipi")
                    If TipoOracle = "INDUSTRIA" Then
                        'IpiOutras(PosChave) = IpiOutras(PosChave) + TblCons("Ipi")
                        IcmsOutras(PosChave) = IcmsOutras(PosChave) + TblCons("Ipi")
                        IpiBase(PosChave) = 0
                    End If
                End If
                If (IpiSituacao = UCase("TR") And TipoOracle = "INDUSTRIA") Or TipoOracle <> "INDUSTRIA" Then
                    If TblCons("BaseIpi") <> 0 Then
                        IpiCredito(PosChave) = IpiCredito(PosChave) + TblCons("Ipi")
                    End If
                End If
                If TipoOracle = "INDUSTRIA" Then
                    IpiBase(PosChave) = IpiBase(PosChave) - IpiIsento(PosChave) - IpiOutras(PosChave)
                    If IpiBase(PosChave) < 0 Then IpiBase(PosChave) = 0
                End If
            End If
500
            TblCons.MoveNext
        Wend
        '************************************************************************************************************************
        If MVal(TxtDespAcesAliquota) = 0 And (TotalProdutos - TotalDesconto) <> 0 Then
            PerDespAces = 1 + (TotalDespAces / (TotalProdutos - TotalDesconto))
        Else
            PerDespAces = 1
        End If
        If TxtDespAcesItem <> "" Then PerDespAces = 1
        '************************************************************************************************************************
        If TotalProdutos <> 0 Then
            PercentualDesc = 1 - (TotalDesconto / TotalProdutos)
        Else
            PercentualDesc = 1
        End If
        SdoSt = MVal(TxtIcmsSt)
        UltSt = 0
        For A = 0 To 999
            If Chave(A) <> "" Then
                '****************************************************************************************************************
                '********************************* SUBSTITUCAO TRIB. ENTRA EM OUTRAS ********************************************
                '****************************************************************************************************************
                If MVal(IcmsSt(A)) > 0 Then
                    PerSt = MVal(TxtIcmsSt) / TotalIcmsStPer
                    IcmsSt(A) = Int(MVal(IcmsSt(A)) * PerSt * 100 + 0.5) / 100
                    SdoSt = SdoSt - IcmsSt(A)
                    UltSt = A
                End If
                '****************************************************************************************************************
                IcmsSt(A) = Int(IcmsSt(A) * 100 + 0.5) / 100
                IcmsContabil(A) = Int(IcmsContabil(A) * 100 + 0.5) / 100 + IcmsSt(A)
                IcmsBase(A) = Int(IcmsBase(A) * 100 + 0.5) / 100
                IcmsIsento(A) = Int(IcmsIsento(A) * 100 + 0.5) / 100
                IcmsOutras(A) = Int(IcmsOutras(A) * 100 + 0.5) / 100
                IpiBase(A) = Int(IpiBase(A) * 100 + 0.5) / 100
                IpiIsento(A) = Int(IpiIsento(A) * 100 + 0.5) / 100
                IpiOutras(A) = Int(IpiOutras(A) * 100 + 0.5) / 100
                IpiCredito(A) = Int(IpiCredito(A) * 100 + 0.5) / 100
            End If
        Next A
        IcmsSt(UltSt) = IcmsSt(UltSt) + SdoSt
        
600
        If TxtCfop <> "0000" And TxtFiscaisCalcular = "X" And TxtTipoGems <> "5" And TxtEmpresa <= "50" Then
            For A = 0 To 999
                If Chave(A) <> "" And Val(Mid(Chave(A), 5, 4)) <> 0 Then
                    '************************************************************************************************************
                    VIcmsBase = IcmsBase(A) * 100
                    VIcmsIsento = IcmsIsento(A) * 100
                    VIcmsOutras = IcmsOutras(A) * 100
                    '************************************************************************************************************
                    IcmsBase(A) = Int(VIcmsBase + 0.5) / 100
                    IcmsIsento(A) = Int(VIcmsIsento + 0.5) / 100
                    IcmsOutras(A) = Int(VIcmsOutras + 0.5) / 100
                    '************************************************************************************************************
                    TotChCont = IcmsBase(A) * 100 + IcmsIsento(A) * 100 + IcmsOutras(A) * 100
                    If TotChCont > 0 Then
                        '********************************************************************************************************
                        'CFOP SUBST.TRIB. PARA GAZ
                        '********************************************************************************************************
                        If Right(TxtCfop, 3) = "652" Then
                            Chave(A) = Left(Chave(A), 5) + "652" + Mid(Chave(A), 9)
                            IcmsOutras(A) = IcmsOutras(A) + IcmsIsento(A)
                            IcmsIsento(A) = 0
                        End If
                        '********************************************************************************************************
                        'CFOP SUBST.TRIB. PARA BEBIDAS
                        '********************************************************************************************************
                      '  If Mid(Chave(A), 5, 4) = "2403" Or Mid(Chave(A), 6, 3) = "910" Then
                      '      Chave(A) = Left(Chave(A), 17) + "OU"
                      '      IcmsOutras(A) = IcmsOutras(A) + IcmsSt(A)
                      '      IcmsSt(A) = 0
                      '  End If
                        '********************************************************************************************************
                        SQL = "INSERT INTO EstGemsFiscaisTmp (" + Chr(13)
                        SQL = SQL + "Registro," + Chr(13)
                        SQL = SQL + "TipoMovimento," + Chr(13)
                        SQL = SQL + "Cfop," + Chr(13)
                        SQL = SQL + "Aliquota," + Chr(13)
                        SQL = SQL + "Decreto," + Chr(13)
                        SQL = SQL + "IcmsBase," + Chr(13)
                        SQL = SQL + "IcmsSt," + Chr(13)
                        SQL = SQL + "IcmsIsento," + Chr(13)
                        SQL = SQL + "IcmsOutras," + Chr(13)
                        SQL = SQL + "IpiBase," + Chr(13)
                        SQL = SQL + "IpiIsento," + Chr(13)
                        SQL = SQL + "IpiOutras," + Chr(13)
                        SQL = SQL + "IpiCredito )" + Chr(13)
                        SQL = SQL + "Values (" + Chr(13)
                        SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
                        SQL = SQL + AspTip + Mid(Chave(A), 1, 3) + AspTip + "," + Chr(13)
                        SQL = SQL + AspTip + Mid(Chave(A), 5, 4) + AspTip + "," + Chr(13)
                        MascTip = "99#.###": MascCpo = Val(Mid(Chave(A), 10, 2)): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "####": MascCpo = Val(Mid(Chave(A), 13, 4)): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IcmsBase(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IcmsSt(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IcmsIsento(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IcmsOutras(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IpiBase(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IpiIsento(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IpiOutras(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
                        MascTip = "9999999#.##": MascCpo = IpiCredito(A): Mascara
                        SQL = SQL + MSqlStr(MascRet) + ")"
                        AbreTabela.SqlSELECT (SQL)
                    End If
                End If
            Next A
            '********************************************************************************************************************
            '************************************* PROPORCIONAL DE PAUTA FISCAL *************************************************
            '********************************************************************************************************************
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(IcmsBase) AS IcmsBase"
            SQL = SQL + " FROM  EstGemsFiscaisTmp"
            Set TblConsPauta = AbreTabela.SqlSELECT(SQL)
            TotalBaseIcms = 0: If Not (IsNull(TblConsPauta("IcmsBase"))) Then TotalBaseIcms = TblConsPauta("IcmsBase")
            Set TblConsPauta = Nothing
            '********************************************************************************************************************
            If MVal(TxtPautaFiscal) <> 0 And TotalBaseIcms <> 0 Then
                PerPauta = 1 + ((MVal(TxtPautaFiscal) - TotalBaseIcms) / TotalBaseIcms)
                Pauta = MVal(TxtPautaFiscal) - TotalBaseIcms
            Else
                PerPauta = 1
                Pauta = 0
            End If
            '********************************************************************************************************************
            SQL = "UPDATE EstGemsFiscaisTmp SET "
            SQL = SQL + " IcmsBase = IcmsBase *" + AspTip + MStr(PerPauta) + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        If TotalValorTotal <> 0 Then
            If TxtFreteItem <> "X" Then
                If TotalValorTotal - TotalSegFrete + TotalDespAces + TotalDesconto <> 0 Then
                    PerFrete = ((TotalSegFrete) / (TotalValorTotal - TotalSegFrete + TotalDespAces + TotalDesconto))
                Else
                    PerFrete = 0
                End If
            Else
                PerFrete = 0
            End If
            If TxtDespAcesItem <> "X" Then
                If TotalValorTotal - TotalSegFrete + TotalDespAces + TotalDesconto <> 0 Then
                    PerDespAces = ((TotalDespAces) / (TotalValorTotal - TotalSegFrete + TotalDespAces + TotalDesconto))
                Else
                    PerDespAces = 0
                End If
            Else
                PerDespAces = 0
            End If
            If TxtDescontoItem <> "X" Then
                If TotalValorTotal - TotalSegFrete + TotalDespAces + TotalDesconto <> 0 Then
                    PerDesconto = ((TotalDesconto) / (TotalValorTotal - TotalSegFrete + TotalDespAces + TotalDesconto))
                Else
                    PerDesconto = 0
                End If
            Else
                PerDesconto = 0
            End If
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If TxtTipoGems <> "5" Then
                    '************************************************************************************************************
                    '***************************** CUSTO ************************************************************************
                    '************************************************************************************************************
                    If (TblCons("Embalagem") * TblCons("Quantidade")) <> 0 Then
                        SQL = " SELECT CreditoIcms, DebitoIpi FROM CadProduto WHERE Codigo =  " + MSqlStr(TblCons("Produto"))
                        Set TblConsPro = AbreTabela.SqlSELECT(SQL)
                        Total = 0: If Not (IsNull(TblCons("Total"))) Then Total = TblCons("Total")
                        CUSTO = (Total / (TblCons("Embalagem") * TblCons("Quantidade")))
                        If TxtFreteItem = "X" Then
                            CUSTO = CUSTO + ((TblCons("SegFrete")) / (TblCons("Embalagem") * TblCons("Quantidade")))
                            CUSTO = CUSTO - ((TblCons("SegFrete")) / (TblCons("Embalagem") * TblCons("Quantidade"))) * MVal(TxtFreteAliquota) / 100
                        Else
                            CUSTO = CUSTO + (Total / (TblCons("Embalagem") * TblCons("Quantidade"))) * PerFrete
                            CUSTO = CUSTO - ((Total / (TblCons("Embalagem") * TblCons("Quantidade"))) * PerFrete) * MVal(TxtFreteAliquota) / 100
                        End If
                        If TxtDespAcesItem = "X" Then
                            CUSTO = CUSTO + ((TblCons("DespAces")) / (TblCons("Embalagem") * TblCons("Quantidade")))
                            CUSTO = CUSTO - ((TblCons("DespAces")) / (TblCons("Embalagem") * TblCons("Quantidade"))) * MVal(TxtFreteAliquota) / 100
                        Else
                            CUSTO = CUSTO + (Total / (TblCons("Embalagem") * TblCons("Quantidade"))) * PerDespAces
                            CUSTO = CUSTO - ((Total / (TblCons("Embalagem") * TblCons("Quantidade"))) * PerDespAces) * MVal(TxtDespAcesAliquota) / 100
                        End If
                        CUSTO = CUSTO - (TblCons("Desconto") / (TblCons("Embalagem") * TblCons("Quantidade")))
                        If Not (IsNull(TblConsPro("CreditoIcms"))) Then
                            If TblConsPro("CreditoIcms") = "X" Then
                                CUSTO = CUSTO - (TblCons("BaseIcms") * TblCons("Icms") / 100) / (TblCons("Embalagem") * TblCons("Quantidade"))
                            End If
                        End If
                        If Not (IsNull(TblConsPro("DebitoIpi"))) Then
                            If TblConsPro("DebitoIpi") = "X" Then
                                CUSTO = CUSTO + ((TblCons("Ipi")) / (TblCons("Embalagem") * TblCons("Quantidade")))
                            End If
                        End If
                    End If
                    Set TblConsPro = Nothing
                Else
                    If (TblCons("Embalagem") * TblCons("Quantidade")) <> 0 Then
                        CUSTO = (Total / (TblCons("Embalagem") * TblCons("Quantidade")))
                    Else
                        CUSTO = Total
                    End If
                End If
                If CUSTO <> TblCons("Custo") Then
                    SQL = "UPDATE EstGemsItemTmp SET "
                    MascTip = "999999999999#.####": MascCpo = CUSTO: Mascara
                    SQL = SQL + " Custo = " + MSqlStr(MascRet)
                    SQL = SQL + " WHERE "
                    SQL = SQL + " Produto = " + MSqlStr(TblCons("Produto"))
                    AbreTabela.SqlSELECT (SQL)
                End If
                TblCons.MoveNext
            Wend
        End If
    End If
    Set TblCons = Nothing
900
    '****************************************************************************************************************************
    If (Embalagem * Quantidade) <> 0 Then
        SQL = "UPDATE EstGemsItemTmp SET "
        SQL = SQL + " Custo = Total / (Embalagem * Quantidade)"
        SQL = SQL + " WHERE "
        SQL = SQL + " Custo = 0 OR Custo IS NULL"
        SQL = SQL + " AND "
        SQL = SQL + "(Embalagem * Quantidade) <> 0"
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If (TxtTipoGems = "4" And TxtDocumentoEspecie = "RQ") Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " SUM(Total) AS TotalValorContabil"
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsItemTmp  "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TotalValorContabil = 0: If Not (IsNull(TblCons("TotalValorContabil"))) Then TotalValorContabil = TblCons("TotalValorContabil")
        TotalValorTotal = TotalValorContabil
        GoTo 10000
    End If
    If TxtFiscaisCalcular = "" Then
        GoTo 10000
    End If
    If TxtTipoGems = "1" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Ordem AS " + DBGridPagar.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Vencimento AS " + DBGridPagar.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Programacao AS " + DBGridPagar.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Valor AS " + DBGridPagar.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.DescontoData AS " + DBGridPagar.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.DescontoValor AS " + DBGridPagar.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Empresa AS " + DBGridPagar.Columns(6).DataField + "  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsPagarTmp"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If TblCons("Empresa") > "50" Then
                    TotalValorContabil = TotalValorContabil - TblCons("Valor")
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        TotalValorTotal = TotalValorTotal + MVal(TxtIcmsSt)
    End If
1000
    If TxtDocumentoEspecie = "CT" Then
        '************************************************************************************************************************
        '***************************************** TOTAIS ***********************************************************************
        '************************************************************************************************************************
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " SUM(IcmsBase) AS IcmsBase,"
        SQL = SQL + " SUM(IcmsBase * Aliquota / 100) AS Icms "
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsFiscaisTmp  "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TotalBaseIcms = 0: If Not (IsNull(TblCons("IcmsBase"))) Then TotalBaseIcms = TblCons("IcmsBase") - Pauta
        TotalIcms = 0: If Not (IsNull(TblCons("Icms"))) Then TotalIcms = TblCons("Icms")
        Set TblCons = Nothing
        MascTip = "999999999999#,##": MascCpo = TotalIcms + 0.005: Mascara: TxtIcms = MascRet
        MascTip = "999999999999#,##": MascCpo = TotalBaseIcms: Mascara: TxtBaseIcms = MascRet
    End If
10000
    If TxtContabilCalcular = "X" And TxtDocumentoEspecie <> "PS" Then
        '************************************************************************************************************************
        '***************************************** TOTAIS ***********************************************************************
        '************************************************************************************************************************
        SQL = " SELECT COUNT(*)  " + Chr(13)
        SQL = SQL + " FROM EstGemsItemTmp  "
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) <> 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " SUM(IcmsBase) AS IcmsBase,"
            SQL = SQL + " SUM(IcmsBase * Aliquota / 100) AS Icms "
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " EstGemsFiscaisTmp  "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TotalBaseIcms = 0: If Not (IsNull(TblCons("IcmsBase"))) Then TotalBaseIcms = TblCons("IcmsBase") - Pauta
            TotalIcms = 0: If Not (IsNull(TblCons("Icms"))) Then TotalIcms = TblCons("Icms")
            Set TblCons = Nothing
            '********************************************************************************************************************
            TotalValorContabil = TotalValorContabil + MVal(TxtIcmsSt)
            '********************************************************************************************************************
            If TxtTipoGems = "2" And TxtEmpresaSaida = EmpresaBasica Then
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " SUM(Total) AS Total"
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " EstGemsItemTmp  "
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                TotalValorContabil = TblCons(0)
                TotalValorTotal = TblCons(0)
                Set TblCons = Nothing
            End If
            '********************************************************************************************************************
            '********************************** IMPOSTO DEVIDO PARA MICRO EMPRESA / EMPRESA SIMPLES *****************************
            '********************************************************************************************************************
            If TipoEmpresa = "M" And TxtTipoGems = "1" And Right(LblDocumentoEmitenteDescricao, 2) <> EmpresaUF Then
                SQL = " SELECT Decreto,BaseIcms,Total,Icms" + Chr(13)
                SQL = SQL + " FROM EstGemsItemTmp  "
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                Tot_M_Icms = 0
                Tot_M_IcmsInt = 0
                If Not (TblCons.EOF) Then
                   TblCons.MoveFirst
                   While Not (TblCons.EOF)
                        Tot_M_Icms = Tot_M_Icms + Round(MVal(TblCons("BaseIcms")) * MVal(TblCons("Icms")) / 100, 2)
                        ChaveDecreto = TblCons("Decreto") + "-SP-1" + Right(TxtCfop, 3)
                        SQL = " SELECT * FROM LivDepartamento " + Chr(13)
                        SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto) + Chr(13)
                        Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsDecreto.EOF) Then
                            Aliquota = TblConsDecreto("IcmsAliquota")
                            BaseCalc = TblConsDecreto("IcmsBase")
                            If Trim(TipoFornecedorSimples) = "" Then
                               Tot_M_IcmsInt = Tot_M_IcmsInt + Round(MVal(TblCons("BaseIcms")) * Aliquota / 100, 2)
                            Else
                               If Aliquota > 12 Then
                                  Tot_M_IcmsInt = Tot_M_IcmsInt + Round((MVal(TblCons("Total")) * (Aliquota - 12) / 100) * BaseCalc / 100, 2)
                               End If
                            End If
                        End If
                        Set TblConsDecreto = Nothing
                       TblCons.MoveNext
                   Wend
                End If
                Set TblCons = Nothing
                If Trim(TipoFornecedorSimples) = "" Then
                   TxtIcmsDevido = PFormat(Tot_M_IcmsInt - Tot_M_Icms, "999999999999#,##")
                Else
                   TxtIcmsDevido = PFormat(Tot_M_IcmsInt, "999999999999#,##")
                End If
            End If
            '********************************************************************************************************************
            TotalValorContabil = TotalValorContabil + MVal(TxtDespDiversas) + MVal(TxtDespDiversasTr)
            TotalValorTotal = TotalValorTotal + MVal(TxtDespDiversas) + MVal(TxtDespDiversasTr)
            '********************************************************************************************************************
            MascTip = "999999999999#,##": MascCpo = TotalIpi: Mascara: TxtIpi = MascRet
            MascTip = "999999999999#,##": MascCpo = Round(TotalIcms, 2): Mascara: TxtIcms = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalSegFrete: Mascara: TxtSegFrete = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalDespAces: Mascara: TxtDespAces = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalDesconto: Mascara: TxtDescontoProduto = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalBaseIpi: Mascara: TxtBaseIpi = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalBaseIcms: Mascara: TxtBaseIcms = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalValorContabil: Mascara: TxtValorContabil = MascRet
            MascTip = "999999999999#,##": MascCpo = TotalValorTotal: Mascara: TxtValorTotal = MascRet
            '********************************************************************************************************************
        End If
        If TxtTipoGems = "1" Or TxtTipoGems = "4" Or ((TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO") And TxtTipoGems = "6") Or TxtTipoGems = "7" Or TxtTipoGems = "8" Then CalcularAplicacao
    End If
    If Receber = False Then
        TxtAReceber = "0,00"
    End If
    '****************************************************************************************************************************
    LblObsFiscal = ""
    For A = 0 To 4
        If Trim(ObsFiscal(A)) <> "" Then LblObsFiscal = LblObsFiscal + "   [" + ObsFiscal(A) + "]   "
    Next A
    LblObsFiscal.Visible = False: If Trim(LblObsFiscal) <> "" Then LblObsFiscal.Visible = True
    '****************************************************************************************************************************
    'CmdGnre_Click
    '****************************************************************************************************************************
    DisplayFiscais
    DisplayPagar
End Sub
Private Sub CalcularPrazo()
    If IntegracaoTerceiros = True Then Exit Sub
    If TxtDocumentoData = "" Then TxtDocumentoData = TblWorkEmp("Data")
    If Opcao = "V" Then Exit Sub
    Screen.MousePointer = vbHourglass
    If InStr(TxtPrazo, "*") Then Calc = "*" Else Calc = ""
    TxtPrazo = ""
    SQL = "SELECT Vencimento FROM EstGemsPagarTmp ORDER BY Vencimento"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Parcela = 0
        While Not (TblCons.EOF)
            Parcela = Parcela + 1
            If Parcela > 1 Then
                TxtPrazo = TxtPrazo + "/"
            End If
            TxtPrazo = TxtPrazo + CStr(CDate(TblCons("Vencimento")) - CDate(TxtDocumentoData))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    TxtPrazo = TxtPrazo + Calc
    Screen.MousePointer = 0
End Sub
Private Sub CalcularPagar()
    If Pagar = False Then Exit Sub
    If Opcao = "V" Then Exit Sub
    If IntegracaoTerceiros = True Then Exit Sub
    If TxtTipoGems = "" Then Exit Sub
    If TxtValorTotal = "" Then Exit Sub
    If TxtDocumentoData = "" Then Exit Sub
    If TxtPagarCalcular = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Count(*) FROM EstGemsPagarTmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If InStr(TxtPrazo, "*") Then
        If TblCons(0) <> 0 Then
            Screen.MousePointer = 0
            Exit Sub
        End If
    End If
    If TblCons(0) <> 0 Then
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        SQL = "DELETE EstGemsPagarTmp "
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TxtPrazo = "" Then TxtPrazo = "0"
    Parcela = 1
    For A = 1 To Len(Trim(TxtPrazo))
        If Mid(TxtPrazo, A, 1) = "/" Then
            Parcela = Parcela + 1
        End If
    Next A
    Total = MVal(TxtValorTotal)
    Ordem = 1
    ValorParcela = Total
    ValorParcelaDesc = TotalDescDupl
    For A = 1 To Len(Trim(TxtPrazo))
        If Mid(TxtPrazo, A, 1) = "/" Then
            ValorParcela = Int(Total / Parcela * 100) / 100
            ValorParcelaDes = Int(TotalDescDupl / Parcela * 100) / 100
            GoSub Incluir
            Ordem = Ordem + 1
            Parcela = Parcela - 1
            Total = Total - ValorParcela
            TotalDescDupl = TotalDescDupl - ValorParcelaDes
            Prazo = ""
        Else
            Prazo = Prazo + Mid(TxtPrazo, A, 1)
        End If
    Next A
    ValorParcela = Total
    ValorParcelaDes = TotalDescDupl
    GoSub Incluir
1000
    '****************************************************************************************************************************
    If CalculoAutomatico = False Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Ordem AS " + DBGridPagar.Columns(0).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Vencimento AS " + DBGridPagar.Columns(1).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Programacao AS " + DBGridPagar.Columns(2).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Valor AS " + DBGridPagar.Columns(3).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.DescontoData AS " + DBGridPagar.Columns(4).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.DescontoValor AS " + DBGridPagar.Columns(5).DataField + " ," + Chr(13)
        SQL = SQL + " EstGemsPagarTmp.Empresa AS " + DBGridPagar.Columns(6).DataField + "  " + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " EstGemsPagarTmp  " + Chr(13)
        SQL = SQL + " ORDER BY EstGemsPagarTmp.Ordem "
        '************************************************************************************************************************
        TblGridEstGemsPagar.Close
        TblGridEstGemsPagar.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridPagar.DataSource = TblGridEstGemsPagar
        If Not (TblGridEstGemsPagar.EOF) Then TblGridEstGemsPagar.MoveLast
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Exit Sub
Incluir:
    SQL = "INSERT INTO EstGemsPagarTmp (" + Chr(13)
    SQL = SQL + "Registro," + Chr(13)
    SQL = SQL + "Ordem," + Chr(13)
    SQL = SQL + "Vencimento," + Chr(13)
    SQL = SQL + "Programacao," + Chr(13)
    SQL = SQL + "Valor," + Chr(13)
    SQL = SQL + "DescontoData," + Chr(13)
    SQL = SQL + "DescontoValor," + Chr(13)
    SQL = SQL + "Empresa) " + Chr(13)
    SQL = SQL + "Values (" + Chr(13)
    SQL = SQL + MSqlStr(TxtRegistro) + "," + Chr(13)
    SQL = SQL + MSqlStr(MFormat(Ordem, "##")) + "," + Chr(13)
    SQL = SQL + MSqlDat(Format(CDate(TxtDocumentoData) + Val(Prazo), "DD/MM/YYYY")) + "," + Chr(13)
    SQL = SQL + MSqlDat(Format(CDate(TxtDocumentoData) + Val(Prazo), "DD/MM/YYYY")) + "," + Chr(13)
    SQL = SQL + MSqlNum(ValorParcela) + "," + Chr(13)
    SQL = SQL + MSqlDat(Format(CDate(TxtDocumentoData) + Val(Prazo), "DD/MM/YYYY")) + "," + Chr(13)
    SQL = SQL + MSqlNum(ValorParcelaDes) + "," + Chr(13)
    SQL = SQL + MSqlStr(EmpresaBasica) + ")"
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub AjusteCalculo()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Registro " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " EstGems"
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " (TipoGems = " + MSqlStr("4") + " OR TipoGems = " + MSqlStr("7") + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " (ValorTotal  = " + MSqlStr("0") + Chr(13)
    SQL = SQL + " OR " + Chr(13)
    SQL = SQL + " ValorTotal  IS NULL)" + Chr(13)
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    If Not (TblEstGems.EOF) Then
        TblEstGems.MoveFirst
        While Not (TblEstGems.EOF)
            Ler_Tabela
            Calcular
            Opcao = "A"
            Gravar_Tabela
            TblEstGems.MoveNext
        Wend
    End If
    Set TblEstGems = Nothing
    Limpa_Campos
    Ativa_Botao
    Screen.MousePointer = 0
End Sub
Private Sub FraDesconto_DblClick()
    FraDesconto.Visible = False
End Sub
Private Sub CmdDesconto_Click()
    FraDesconto.Visible = True
    TxtDescTipo.SetFocus
End Sub
Private Sub CmdDesconto_KeyPress(KeyAscii As Integer)
    CmdDesconto_Click
End Sub
Private Sub TxtDescTipo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDescTipo.SelStart = 0
    TxtDescTipo.SelLength = Len(TxtDescTipo)
    TxtDescTipo.BackColor = &H80000016
End Sub
Private Sub TxtDescTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDescTipo = ""
        FocoPoint = True
        Set Foco = Me.TxtDescTipo
        FrmGridCadTipoMovimentoDesc.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtDescTipo = "" Then
            CalcularDesconto
            TxtValorTotal.SetFocus
            Exit Sub
        Else
            Sendkeys "{TAB}"
            Exit Sub
        End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescTipo_LostFocus()
    TxtDescTipo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDescTipo) <> 0 Then
        MascTip = "###": MascCpo = TxtDescTipo: Mascara: TxtDescTipo = MascRet
        DescricaoDescTipo
    End If
End Sub
Private Sub DescricaoDescTipo()
    SQL = "SELECT Nome, DescDedutDupl,Outra_3 FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtDescTipo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If IsNull(TblCons("DescDedutDupl")) Then
            DescDupl = " "
        Else
            DescDupl = "D"
        End If
        LblDescTipoDescricao.Caption = Left(TblCons("Nome") + Space(32), 32) + DescDupl
        If IsNull(TblCons("Outra_3")) Then
            MsgBox "Tipo de Movimento Não Autorizado Desconto !!!", vbExclamation, "Atenção  ! ! !"
            TxtDescTipo = ""
            LblDescTipoDescricao.Caption = ""
            TxtDescTipo.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
    Else
        LblDescTipoDescricao.Caption = ""
        If TxtDescTipo <> "" Then
            MsgBox "Tipo de Movimento Não Cadastrado", vbExclamation, "Atenção  ! ! !"
            TxtDescTipo.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtDescTipoValor_GotFocus()
    TxtDescTipoValor.SelStart = 0
    TxtDescTipoValor.SelLength = Len(TxtDescTipoValor)
    TxtDescTipoValor.BackColor = &H80000016
End Sub
Private Sub TxtDescTipoValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescTipoValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtDescTipo.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescTipoValor_LostFocus()
    If TxtDescTipo = "" Then Exit Sub
    Dim Cpo(999)
    TxtDescTipoValor.BackColor = &H80000005
    If Len(TxtDescTipoValor) <> 0 Then
        MascTip = "99999999#,##": MascCpo = TxtDescTipoValor: Mascara: TxtDescTipoValor = MascRet
        If MVal(TxtDescTipoValor) > 0 Then
            BB = 0
            For A = 0 To ListaDesconto.ListCount - 1
                If Left(ListaDesconto.List(A), 3) <> TxtDescTipo Then
                    BB = BB + 1
                    Cpo(BB) = ListaDesconto.List(A)
                End If
            Next A
            ListaDesconto.Clear
            For A = 1 To BB
                ListaDesconto.AddItem (Cpo(A))
            Next A
            ListaDesconto.AddItem (TxtDescTipo + "-" + Left(LblDescTipoDescricao + Space(33), 33) + MascRet)
            TxtDescTipo = ""
            LblDescTipoDescricao = ""
            TxtDescTipoValor = ""
        Else
            TxtDescTipoValor.SetFocus
        End If
    End If
End Sub
Private Sub CalcularDesconto()
    If Opcao = "V" Then Exit Sub
    If IntegracaoTerceiros = True Then Exit Sub
    FraDesconto.Visible = False
    Total = 0: TotalDescDupl = 0
    For A = 0 To ListaDesconto.ListCount - 1
        If Mid(ListaDesconto.List(A), 37, 1) = "D" Then
            TotalDescDupl = TotalDescDupl + MVal(Mid(ListaDesconto.List(A), 38))
        Else
            Total = Total + MVal(Mid(ListaDesconto.List(A), 38))
        End If
    Next A
    MascTip = "999999999999#,##": MascCpo = Total: Mascara: TxtDesconto = MascRet
    MascTip = "999999999999#,##": MascCpo = TotalDescDupl: Mascara
    LblDedutivelPagar.Visible = False
    If TotalDescDupl <> 0 Then
        LblDedutivelPagar.Visible = True
        LblDedutivelPagar = "VALOR DEDUTIVEL NO PAGAR : " + MascRet
    End If
    MascTip = "999999999999#,##": MascCpo = MVal(TxtValorContabil) - MVal(TxtDesconto) - MVal(TxtDespDiversas) - MVal(TxtDespDiversasTr): Mascara: TxtValorTotal = MascRet
End Sub
Private Sub CarregaListaDesconto()
    ListaDesconto.Clear
    SQL = "SELECT * FROM EstGemsDesc WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            MascTip = "99999999#,##": MascCpo = TblCons("Valor"): Mascara
            SQL = "SELECT Nome, DescDedutDupl FROM CadTipoMovimento WHERE Codigo = " + AspTip + TblCons("TipoMovimento") + AspTip
            Set TblConsTipo = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblConsTipo("DescDedutDupl")) Then
                DescDupl = " "
            Else
                DescDupl = "D"
            End If
            ListaDesconto.AddItem (TblCons("TipoMovimento") + "-" + Left(TblConsTipo("Nome") + Space(32), 32) + DescDupl + MascRet)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    CalcularDesconto
End Sub
Private Sub ListaDesconto_DblClick()
    ListaDesconto.RemoveItem (ListaDesconto.ListIndex)
    ListaDesconto.SetFocus
End Sub
Private Sub ListaDesconto_KeyPress(KeyAscii As Integer)
    CalcularDesconto
End Sub
Private Sub AjustarFiscais()
    If AjustarFiscaisOk = False Then Exit Sub
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = "01/08/2004": Mascara:
    SQL = "SELECT Registro FROM Estgems "
    SQL = SQL + "WHERE Data >=" + MascRetSql
    SQL = SQL + " AND "
    SQL = SQL + " Registro >='01000001' "
    SQL = SQL + " AND "
    SQL = SQL + " Empresa  =  " + MSqlStr(EmpresaBasica)
    SQL = SQL + "  ORDER BY Registro"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    TblEstGems.MoveFirst
    While Not (TblEstGems.EOF)
        Ler_Tabela
        Calcular
        '************************************************************************************************************************
        SQL = "DELETE EstgemsItem WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO EstgemsItem "
        SQL = SQL + " SELECT * FROM EstGemsItemTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "DELETE EstgemsFiscais WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "INSERT INTO EstgemsFiscais "
        SQL = SQL + " SELECT * FROM EstGemsFiscaisTmp WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        TblEstGems.MoveNext
    Wend
    Set TblEstGems = Nothing
    Screen.MousePointer = 0
    End
End Sub
Private Sub SosGems()
    Open "C:\Linner\Video.TXT" For Input As #1
    Open "F:\GEMS1104.SQL" For Output As #2
    'Arquivo.BeginTrans
    While Not (EOF(1))
        Line Input #1, WW
        WW = Replace(WW, "00/00/", "01/01/")
        If InStr(WW, "SELECT") <> 0 Then
100
            SQL = Trim(WW)
            Me.Caption = WW
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                Registro = TblCons("Registro")
                'SQL = "SELECT COUNT(*) FROM EstGemsItem WHERE Registro = " + +msqlstr( Registro )
                'Set TblConsC = AbreTabela.SqlSELECT(SQL)
                'If TblConsC(0) = 0 Then
                'Set TblConsC = Nothing
                While Not (EOF(1))
                    Line Input #1, WW
                    WW = (UCase(WW))
                    WW = Replace(WW, "00/00/", "01/01/")
                    If InStr(WW, "SELECT") <> 0 Then GoTo 100
                    If Left(Trim$(WW), 6) = "INSERT" Then
                        If InStr(WW, "INSERT INTO ESTGEMSITEM") <> 0 Then
                            SQL = Replace(WW, "PPPPPPPP", Registro)
                            AbreTabela.SqlSELECT (SQL)
                            Print #2, SQL + ";"
                        End If
                        If InStr(WW, "INSERT INTO ESTGEMSPAGAR") <> 0 Then
                            SQL = "SELECT COUNT(*) FROM EstGemsPagar WHERE Registro = " + MSqlStr(Registro)
                            Set TblConsC = AbreTabela.SqlSELECT(SQL)
                            If TblConsC(0) = 0 Then
                                Set TblConsC = Nothing
                                SQL = Replace(WW, "PPPPPPPP", Registro)
                                AbreTabela.SqlSELECT (SQL)
                                Print #2, SQL + ";"
                            End If
                        End If
                    End If
                Wend
                Set TblConsC = Nothing
            End If
            'End If
        End If
    Wend
    Close
    'Arquivo.CommitTrans
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ControlFormOk = False
    '****************************************************************************************************************************
    ServerOk = ""
    '****************************************************************************************************************************
    Limpa_Campos
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    ToolTip.Destroy
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Set FrmEstGems = Nothing
End Sub

