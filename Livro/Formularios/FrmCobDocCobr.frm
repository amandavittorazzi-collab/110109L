VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCobDocCobr 
   Caption         =   "Cadastro de Documentos em Cobrança"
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
   Icon            =   "FrmCobDocCobr.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame2 
      Height          =   5895
      Left            =   60
      TabIndex        =   122
      Top             =   450
      Width           =   11355
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   112
         Top             =   5130
         Width           =   10500
         _Version        =   65536
         _ExtentX        =   18521
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin VB.OptionButton OptCartao 
         Caption         =   "Cartao"
         Height          =   195
         Left            =   7360
         TabIndex        =   120
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5535
         TabIndex        =   119
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   113
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocCobr.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   114
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocCobr.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   115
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
         TabIndex        =   116
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocCobr.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   117
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCobDocCobr.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   118
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCobDocCobr.frx":2052
      End
      Begin TabDlg.SSTab Tabulacao 
         Height          =   4935
         Left            =   90
         TabIndex        =   0
         Top             =   150
         Width           =   11055
         _ExtentX        =   19500
         _ExtentY        =   8705
         _Version        =   393216
         Tabs            =   2
         Tab             =   1
         TabsPerRow      =   2
         TabHeight       =   503
         TabMaxWidth     =   3528
         ShowFocusRect   =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Documentos"
         TabPicture(0)   =   "FrmCobDocCobr.frx":25EC
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame3"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Cobrança"
         TabPicture(1)   =   "FrmCobDocCobr.frx":2608
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "Frame1"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame Frame3 
            Height          =   4550
            Left            =   -74790
            TabIndex        =   1
            Top             =   320
            Width           =   10665
            Begin VB.TextBox TxtAlterado 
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
               Left            =   9150
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   49
               Top             =   2670
               Width           =   1455
            End
            Begin VB.TextBox TxtFinanceiro 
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
               Left            =   10305
               MaxLength       =   1
               TabIndex        =   47
               Top             =   2130
               Width           =   250
            End
            Begin VB.TextBox TxtEfetivado 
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
               Left            =   10305
               MaxLength       =   1
               TabIndex        =   45
               Top             =   1830
               Width           =   250
            End
            Begin VB.TextBox TxtRetransmitido 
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
               Left            =   10305
               MaxLength       =   1
               TabIndex        =   43
               Top             =   1530
               Width           =   250
            End
            Begin VB.TextBox TxtTransmitido 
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
               Left            =   10305
               MaxLength       =   1
               TabIndex        =   41
               Top             =   1230
               Width           =   250
            End
            Begin VB.TextBox TxtAlinea 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1725
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   38
               Top             =   3450
               Width           =   420
            End
            Begin VB.TextBox TxtCobrador 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1725
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   35
               Top             =   3150
               Width           =   420
            End
            Begin VB.TextBox TxtValor 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1215
               Locked          =   -1  'True
               MaxLength       =   16
               TabIndex        =   121
               Top             =   2550
               Width           =   1920
            End
            Begin VB.TextBox TxtPagamento 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   6960
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   32
               Top             =   2220
               Width           =   1100
            End
            Begin VB.TextBox TxtVencimento 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5100
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   30
               Top             =   2250
               Width           =   1100
            End
            Begin VB.TextBox TxtEmissao 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   3240
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   29
               Top             =   2250
               Width           =   1100
            End
            Begin VB.TextBox TxtEntrada 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1230
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   27
               Top             =   2250
               Width           =   1100
            End
            Begin VB.TextBox TxtObservacao 
               Height          =   285
               Left            =   1230
               Locked          =   -1  'True
               MaxLength       =   30
               TabIndex        =   25
               Top             =   1950
               Width           =   3600
            End
            Begin VB.TextBox TxtNome 
               Height          =   285
               Left            =   4440
               Locked          =   -1  'True
               MaxLength       =   30
               TabIndex        =   15
               Top             =   1350
               Width           =   3600
            End
            Begin VB.TextBox TxtAgencia 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   7200
               Locked          =   -1  'True
               MaxLength       =   7
               TabIndex        =   23
               Top             =   1650
               Width           =   840
            End
            Begin VB.TextBox TxtBanco 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5130
               Locked          =   -1  'True
               MaxLength       =   3
               TabIndex        =   21
               Top             =   1650
               Width           =   580
            End
            Begin VB.TextBox TxtEspecie 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2970
               Locked          =   -1  'True
               MaxLength       =   2
               TabIndex        =   19
               Top             =   1650
               Width           =   420
            End
            Begin VB.TextBox TxtDocumento 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1230
               Locked          =   -1  'True
               MaxLength       =   8
               TabIndex        =   17
               Top             =   1650
               Width           =   960
            End
            Begin VB.TextBox TxtCnpjCpf 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1230
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   13
               Top             =   1350
               Width           =   2160
            End
            Begin VB.TextBox TxtResponsavel 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1230
               Locked          =   -1  'True
               MaxLength       =   7
               TabIndex        =   10
               Top             =   1050
               Width           =   840
            End
            Begin VB.TextBox TxtCartao 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1230
               Locked          =   -1  'True
               MaxLength       =   7
               TabIndex        =   7
               Top             =   750
               Width           =   840
            End
            Begin VB.TextBox TxtLoja 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   7620
               MaxLength       =   2
               TabIndex        =   5
               Top             =   450
               Width           =   420
            End
            Begin VB.TextBox TxtRegistro 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1230
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   3
               Top             =   450
               Width           =   1200
            End
            Begin VB.Label LblAlterado 
               AutoSize        =   -1  'True
               Caption         =   "&Alterado :"
               Height          =   195
               Left            =   9150
               TabIndex        =   48
               Top             =   2430
               Width           =   675
            End
            Begin VB.Label LblFinanceiro 
               AutoSize        =   -1  'True
               Caption         =   "&Financeiro :"
               Height          =   195
               Left            =   9135
               TabIndex        =   46
               Top             =   2130
               Width           =   825
            End
            Begin VB.Label LblEfetivado 
               AutoSize        =   -1  'True
               Caption         =   "&Efetivado :"
               Height          =   195
               Left            =   9135
               TabIndex        =   44
               Top             =   1830
               Width           =   765
            End
            Begin VB.Label LblRetransmitido 
               AutoSize        =   -1  'True
               Caption         =   "&Retransmitido :"
               Height          =   195
               Left            =   9135
               TabIndex        =   42
               Top             =   1530
               Width           =   1050
            End
            Begin VB.Label LblTransmitido 
               AutoSize        =   -1  'True
               Caption         =   "&Transmitido :"
               Height          =   195
               Left            =   9135
               TabIndex        =   40
               Top             =   1230
               Width           =   900
            End
            Begin VB.Label LblAlineaDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2190
               TabIndex        =   39
               Top             =   3450
               Width           =   5895
            End
            Begin VB.Label LblAlínea 
               AutoSize        =   -1  'True
               Caption         =   "&Alínea :"
               Height          =   195
               Left            =   120
               TabIndex        =   37
               Top             =   3480
               Width           =   555
            End
            Begin VB.Label LblCobradorDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2190
               TabIndex        =   36
               Top             =   3150
               Width           =   5895
            End
            Begin VB.Label LblCobrador 
               AutoSize        =   -1  'True
               Caption         =   "&Local de Cobrança :"
               Height          =   195
               Left            =   120
               TabIndex        =   33
               Top             =   3180
               Width           =   1440
            End
            Begin VB.Label LblValor 
               AutoSize        =   -1  'True
               Caption         =   "&Valor :"
               Height          =   195
               Left            =   165
               TabIndex        =   34
               Top             =   2550
               Width           =   450
            End
            Begin VB.Label LblPagamento 
               AutoSize        =   -1  'True
               Caption         =   "&Pagto:"
               Height          =   195
               Left            =   6420
               TabIndex        =   31
               Top             =   2280
               Width           =   465
            End
            Begin VB.Label LblVencimento 
               AutoSize        =   -1  'True
               Caption         =   "&Vencto:"
               Height          =   195
               Left            =   4500
               TabIndex        =   123
               Top             =   2280
               Width           =   555
            End
            Begin VB.Label LblEmissão 
               AutoSize        =   -1  'True
               Caption         =   "&Emissão:"
               Height          =   195
               Left            =   2580
               TabIndex        =   28
               Top             =   2280
               Width           =   630
            End
            Begin VB.Label LblEntrada 
               AutoSize        =   -1  'True
               Caption         =   "&Entrada :"
               Height          =   195
               Left            =   165
               TabIndex        =   26
               Top             =   2250
               Width           =   645
            End
            Begin VB.Label LblObservação 
               AutoSize        =   -1  'True
               Caption         =   "&Observação :"
               Height          =   195
               Left            =   165
               TabIndex        =   24
               Top             =   1950
               Width           =   960
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   195
               Left            =   3810
               TabIndex        =   14
               Top             =   1380
               Width           =   510
            End
            Begin VB.Label LblAgência 
               AutoSize        =   -1  'True
               Caption         =   "&Agência :"
               Height          =   195
               Left            =   6420
               TabIndex        =   22
               Top             =   1710
               Width           =   675
            End
            Begin VB.Label LblBanco 
               AutoSize        =   -1  'True
               Caption         =   "&Banco :"
               Height          =   195
               Left            =   4470
               TabIndex        =   20
               Top             =   1710
               Width           =   555
            End
            Begin VB.Label LblEspécie 
               AutoSize        =   -1  'True
               Caption         =   "&Espécie :"
               Height          =   195
               Left            =   2250
               TabIndex        =   18
               Top             =   1680
               Width           =   660
            End
            Begin VB.Label LblDocumento 
               AutoSize        =   -1  'True
               Caption         =   "&Documento :"
               Height          =   195
               Left            =   165
               TabIndex        =   16
               Top             =   1650
               Width           =   915
            End
            Begin VB.Label LblCnpfCpf 
               AutoSize        =   -1  'True
               Caption         =   "&Cnpf/Cpf :"
               Height          =   195
               Left            =   180
               TabIndex        =   12
               Top             =   1350
               Width           =   735
            End
            Begin VB.Label LblResponsavelDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2130
               TabIndex        =   11
               Top             =   1050
               Width           =   5895
            End
            Begin VB.Label LblResponsável 
               AutoSize        =   -1  'True
               Caption         =   "&Responsável :"
               Height          =   195
               Left            =   165
               TabIndex        =   9
               Top             =   1050
               Width           =   1020
            End
            Begin VB.Label LblCartaoDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2130
               TabIndex        =   8
               Top             =   750
               Width           =   5895
            End
            Begin VB.Label LblCartao 
               AutoSize        =   -1  'True
               Caption         =   "&Cartão :"
               Height          =   195
               Left            =   165
               TabIndex        =   6
               Top             =   750
               Width           =   555
            End
            Begin VB.Label LblLoja 
               AutoSize        =   -1  'True
               Caption         =   "&Loja :"
               Height          =   195
               Left            =   6960
               TabIndex        =   4
               Top             =   450
               Width           =   390
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   195
               Left            =   165
               TabIndex        =   2
               Top             =   450
               Width           =   675
            End
         End
         Begin VB.Frame Frame1 
            Height          =   4550
            Left            =   210
            TabIndex        =   67
            Top             =   320
            Width           =   10665
            Begin VB.Frame FraCmc7 
               Height          =   4155
               Left            =   10440
               TabIndex        =   132
               Top             =   3690
               Width           =   10575
               Begin VB.CommandButton CmdCmc7Cancel 
                  Caption         =   "&Sair"
                  Height          =   1200
                  Left            =   1140
                  Picture         =   "FrmCobDocCobr.frx":2624
                  Style           =   1  'Graphical
                  TabIndex        =   139
                  Top             =   1920
                  Width           =   3000
               End
               Begin Threed.SSFrame FraLeitor 
                  Height          =   795
                  Left            =   960
                  TabIndex        =   133
                  Top             =   240
                  Width           =   8145
                  _Version        =   65536
                  _ExtentX        =   14367
                  _ExtentY        =   1402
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
                  Begin VB.TextBox TxtLeitor 
                     Appearance      =   0  'Flat
                     BackColor       =   &H000000C0&
                     BorderStyle     =   0  'None
                     BeginProperty Font 
                        Name            =   "Courier New"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   -1  'True
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00FFFFFF&
                     Height          =   210
                     Left            =   4320
                     TabIndex        =   134
                     Text            =   "<64101899<0180001175>201003175310Ç"
                     Top             =   270
                     Width           =   3700
                  End
                  Begin VB.Label LblLeitor 
                     Alignment       =   2  'Center
                     BackColor       =   &H000000C0&
                     Caption         =   "PASSE O CHEQUE NO LEITOR"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   21.75
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00FFFFFF&
                     Height          =   585
                     Left            =   100
                     TabIndex        =   137
                     Top             =   120
                     Width           =   4350
                  End
                  Begin VB.Label Label12 
                     BackColor       =   &H000000C0&
                     Caption         =   "------------------------------------------------------------"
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
                     Height          =   255
                     Left            =   4320
                     TabIndex        =   136
                     Top             =   450
                     Width           =   3700
                  End
                  Begin VB.Label Label11 
                     BackColor       =   &H000000C0&
                     Caption         =   "------------------------------------------------------------"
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
                     Height          =   195
                     Left            =   4320
                     TabIndex        =   135
                     Top             =   120
                     Width           =   3700
                  End
               End
               Begin VB.Image Image1 
                  Height          =   1605
                  Left            =   5370
                  Picture         =   "FrmCobDocCobr.frx":2EEE
                  Stretch         =   -1  'True
                  Top             =   1740
                  Width           =   3540
               End
            End
            Begin Threed.SSFrame FraCliente 
               Height          =   1965
               Left            =   8970
               TabIndex        =   125
               Top             =   3510
               Width           =   6705
               _Version        =   65536
               _ExtentX        =   11827
               _ExtentY        =   3466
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
               Begin Threed.SSFrame SSFrame2 
                  Height          =   1065
                  Left            =   360
                  TabIndex        =   126
                  Top             =   390
                  Width           =   5955
                  _Version        =   65536
                  _ExtentX        =   10504
                  _ExtentY        =   1879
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
                  Begin VB.TextBox TxtNomeDir 
                     Height          =   285
                     Left            =   870
                     MaxLength       =   40
                     TabIndex        =   127
                     Top             =   570
                     Width           =   4995
                  End
                  Begin VB.Label LblCartaoDir 
                     Alignment       =   2  'Center
                     BackColor       =   &H80000005&
                     BorderStyle     =   1  'Fixed Single
                     Height          =   285
                     Left            =   870
                     TabIndex        =   130
                     Top             =   210
                     WhatsThisHelpID =   640
                     Width           =   975
                  End
                  Begin VB.Label Label4 
                     AutoSize        =   -1  'True
                     Caption         =   "Cartão : "
                     Height          =   195
                     Left            =   90
                     TabIndex        =   129
                     Top             =   240
                     WhatsThisHelpID =   640
                     Width           =   600
                  End
                  Begin VB.Label Label3 
                     AutoSize        =   -1  'True
                     Caption         =   "&Nome:"
                     Height          =   195
                     Left            =   120
                     TabIndex        =   128
                     Top             =   600
                     WhatsThisHelpID =   640
                     Width           =   465
                  End
               End
            End
            Begin VB.TextBox TxtAlinea2 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2010
               MaxLength       =   2
               TabIndex        =   57
               Top             =   870
               Width           =   420
            End
            Begin VB.TextBox TxtFicha 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5190
               MaxLength       =   6
               TabIndex        =   53
               Top             =   300
               Width           =   735
            End
            Begin VB.TextBox TxtCobradorrenegociado 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5460
               MaxLength       =   2
               TabIndex        =   60
               Top             =   870
               Width           =   435
            End
            Begin VB.TextBox TxtCobrador2 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1000
               MaxLength       =   2
               TabIndex        =   55
               Top             =   870
               Width           =   435
            End
            Begin VB.TextBox TxtConsideracao 
               Height          =   615
               Left            =   6030
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   66
               Top             =   1180
               Width           =   4575
            End
            Begin VB.TextBox TxtObservacaoCobr 
               Height          =   645
               Left            =   1350
               MaxLength       =   255
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   62
               Top             =   1180
               Width           =   4575
            End
            Begin VB.TextBox TxtRegistroCobr 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   1000
               MaxLength       =   10
               TabIndex        =   51
               Top             =   330
               Width           =   1215
            End
            Begin VB.Frame FraRecebimento 
               Caption         =   "Recebimentos:"
               Height          =   950
               Left            =   180
               TabIndex        =   68
               Top             =   1800
               Width           =   10425
               Begin VB.TextBox TxtJuros 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   6300
                  MaxLength       =   16
                  TabIndex        =   79
                  Top             =   540
                  Width           =   1350
               End
               Begin VB.TextBox TxtRecebimentoTaxa 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   8610
                  MaxLength       =   16
                  TabIndex        =   81
                  Top             =   150
                  Width           =   1700
               End
               Begin VB.TextBox TxtRecebimento 
                  Alignment       =   2  'Center
                  Height          =   315
                  Left            =   600
                  MaxLength       =   10
                  TabIndex        =   70
                  Top             =   300
                  Width           =   1200
               End
               Begin VB.TextBox TxtRecebimentovalor 
                  Alignment       =   1  'Right Justify
                  Height          =   315
                  Left            =   8610
                  MaxLength       =   16
                  TabIndex        =   84
                  Top             =   540
                  Width           =   1700
               End
               Begin Threed.SSCommand CmdIgual 
                  Height          =   300
                  Left            =   1830
                  TabIndex        =   71
                  ToolTipText     =   "IgualarBaseData do Sistema"
                  Top             =   310
                  Width           =   255
                  _Version        =   65536
                  _ExtentX        =   450
                  _ExtentY        =   529
                  _StockProps     =   78
                  Caption         =   "="
                  ForeColor       =   255
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Courier"
                     Size            =   9.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelWidth      =   1
               End
               Begin Threed.SSCommand CmdCalcJuros 
                  Height          =   300
                  Left            =   5730
                  TabIndex        =   77
                  ToolTipText     =   "Calcular Juros"
                  Top             =   540
                  Width           =   255
                  _Version        =   65536
                  _ExtentX        =   450
                  _ExtentY        =   529
                  _StockProps     =   78
                  ForeColor       =   255
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Courier"
                     Size            =   9.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelWidth      =   1
                  Picture         =   "FrmCobDocCobr.frx":10F70
               End
               Begin Threed.SSCommand CmdTaxa 
                  Height          =   300
                  Left            =   8340
                  TabIndex        =   83
                  ToolTipText     =   "Adicionar Juros e Taxas ao Valor Recebido"
                  Top             =   540
                  Width           =   255
                  _Version        =   65536
                  _ExtentX        =   450
                  _ExtentY        =   529
                  _StockProps     =   78
                  Caption         =   "+"
                  ForeColor       =   255
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Courier"
                     Size            =   9.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelWidth      =   1
               End
               Begin Threed.SSCommand CmdVisualizarCalcJuros 
                  Height          =   300
                  Left            =   6000
                  TabIndex        =   78
                  ToolTipText     =   "Visualizar Demonstrativo do Juros"
                  Top             =   540
                  Width           =   255
                  _Version        =   65536
                  _ExtentX        =   450
                  _ExtentY        =   529
                  _StockProps     =   78
                  ForeColor       =   255
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Courier"
                     Size            =   9.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BevelWidth      =   1
                  Picture         =   "FrmCobDocCobr.frx":1150A
               End
               Begin VB.Label LblEmissaoRc 
                  Alignment       =   2  'Center
                  BackColor       =   &H00C0C0FF&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   315
                  Left            =   3450
                  TabIndex        =   142
                  Top             =   540
                  Width           =   1605
               End
               Begin VB.Label Label9 
                  AutoSize        =   -1  'True
                  Caption         =   "Valor dos  RCs :"
                  ForeColor       =   &H000000FF&
                  Height          =   210
                  Left            =   2250
                  TabIndex        =   72
                  Top             =   210
                  Width           =   1185
               End
               Begin VB.Label LblValorRc 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0C0FF&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   315
                  Left            =   3450
                  TabIndex        =   73
                  Top             =   150
                  Width           =   1605
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  Caption         =   "Ultimo RC :"
                  ForeColor       =   &H000000FF&
                  Height          =   210
                  Left            =   2250
                  TabIndex        =   74
                  Top             =   585
                  Width           =   765
               End
               Begin VB.Label Label7 
                  AutoSize        =   -1  'True
                  Caption         =   "Base :"
                  ForeColor       =   &H00C00000&
                  Height          =   210
                  Left            =   5200
                  TabIndex        =   75
                  Top             =   210
                  Width           =   465
               End
               Begin VB.Label LblValorBase 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFC0C0&
                  BorderStyle     =   1  'Fixed Single
                  ForeColor       =   &H00000000&
                  Height          =   315
                  Left            =   6060
                  TabIndex        =   141
                  Top             =   150
                  Width           =   1605
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  Caption         =   "&Juros :"
                  Height          =   210
                  Left            =   5200
                  TabIndex        =   76
                  Top             =   585
                  Width           =   495
               End
               Begin VB.Label LblRecebimento 
                  AutoSize        =   -1  'True
                  Caption         =   "&Data :"
                  Height          =   195
                  Left            =   140
                  TabIndex        =   69
                  Top             =   350
                  Width           =   435
               End
               Begin VB.Label LblRecebimentovalor 
                  AutoSize        =   -1  'True
                  Caption         =   "&Valor :"
                  Height          =   195
                  Left            =   7800
                  TabIndex        =   82
                  Top             =   585
                  Width           =   450
               End
               Begin VB.Label LblRecebimentotaxa 
                  AutoSize        =   -1  'True
                  Caption         =   "&Taxa :"
                  Height          =   195
                  Left            =   7770
                  TabIndex        =   80
                  Top             =   210
                  Width           =   450
               End
            End
            Begin VB.Frame FraDatas 
               Caption         =   "Datas:"
               Height          =   1755
               Left            =   180
               TabIndex        =   85
               Top             =   2750
               Width           =   5895
               Begin VB.TextBox TxtInclusao 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1470
                  MaxLength       =   10
                  TabIndex        =   87
                  Top             =   450
                  Width           =   1200
               End
               Begin VB.TextBox TxtRemetidocomissao 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1470
                  MaxLength       =   10
                  TabIndex        =   89
                  Top             =   750
                  Width           =   1200
               End
               Begin VB.TextBox TxtVisita1 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   1470
                  MaxLength       =   10
                  TabIndex        =   91
                  Top             =   1050
                  Width           =   1200
               End
               Begin VB.TextBox TxtVisitaultima 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3960
                  MaxLength       =   10
                  TabIndex        =   93
                  Top             =   480
                  Width           =   1200
               End
               Begin VB.TextBox TxtRetorno 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3960
                  MaxLength       =   10
                  TabIndex        =   95
                  Top             =   780
                  Width           =   1200
               End
               Begin VB.TextBox TxtLiberacao 
                  Alignment       =   2  'Center
                  Height          =   285
                  Left            =   3960
                  MaxLength       =   10
                  TabIndex        =   99
                  Top             =   1410
                  Width           =   1200
               End
               Begin VB.Label LblPgtoDv 
                  Alignment       =   2  'Center
                  BackColor       =   &H80000005&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   285
                  Left            =   3960
                  TabIndex        =   97
                  Top             =   1110
                  Width           =   1200
               End
               Begin VB.Label Label5 
                  AutoSize        =   -1  'True
                  Caption         =   "Pagamento:"
                  Height          =   195
                  Left            =   2910
                  TabIndex        =   96
                  Top             =   1110
                  Width           =   855
               End
               Begin VB.Label LblInclusao 
                  AutoSize        =   -1  'True
                  Caption         =   "&Inclusão :"
                  Height          =   195
                  Left            =   330
                  TabIndex        =   86
                  Top             =   450
                  Width           =   690
               End
               Begin VB.Label LblRemetidocomissao 
                  AutoSize        =   -1  'True
                  Caption         =   "&Comissão :"
                  Height          =   195
                  Left            =   330
                  TabIndex        =   88
                  Top             =   750
                  Width           =   765
               End
               Begin VB.Label LblVisita1 
                  AutoSize        =   -1  'True
                  Caption         =   "&1ª. Visita :"
                  Height          =   195
                  Left            =   330
                  TabIndex        =   90
                  Top             =   1050
                  Width           =   705
               End
               Begin VB.Label LblVisitaultima 
                  AutoSize        =   -1  'True
                  Caption         =   "Última &Visita :"
                  Height          =   195
                  Left            =   2910
                  TabIndex        =   92
                  Top             =   480
                  Width           =   945
               End
               Begin VB.Label LblRetorno 
                  AutoSize        =   -1  'True
                  Caption         =   "&Retorno :"
                  Height          =   195
                  Left            =   2940
                  TabIndex        =   94
                  Top             =   780
                  Width           =   660
               End
               Begin VB.Label LblLiberacao 
                  AutoSize        =   -1  'True
                  Caption         =   "&Liberação :"
                  Height          =   195
                  Left            =   2910
                  TabIndex        =   98
                  Top             =   1440
                  Width           =   795
               End
            End
            Begin VB.Frame FraSCPC 
               Caption         =   "SCPC"
               Height          =   1755
               Left            =   6900
               TabIndex        =   100
               Top             =   2750
               Width           =   3645
               Begin VB.CheckBox ChkScpcbaixaok 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Baixado :"
                  Enabled         =   0   'False
                  Height          =   195
                  Left            =   210
                  TabIndex        =   110
                  Top             =   1440
                  Width           =   975
               End
               Begin VB.CheckBox ChkScpcenviook 
                  Alignment       =   1  'Right Justify
                  Caption         =   "Enviado :"
                  Height          =   195
                  Left            =   210
                  TabIndex        =   108
                  Top             =   1110
                  Width           =   975
               End
               Begin VB.TextBox TxtScpcbaixa 
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1350
                  MaxLength       =   10
                  TabIndex        =   104
                  Top             =   510
                  Width           =   1095
               End
               Begin VB.TextBox TxtScpcenvio 
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1350
                  MaxLength       =   10
                  TabIndex        =   102
                  Top             =   210
                  Width           =   1100
               End
               Begin VB.TextBox TxtScpcCidade 
                  Enabled         =   0   'False
                  Height          =   285
                  Left            =   1350
                  MaxLength       =   2
                  TabIndex        =   106
                  Top             =   810
                  Width           =   375
               End
               Begin VB.Label LblDescricaoScpcCidade 
                  BackColor       =   &H80000005&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   285
                  Left            =   1740
                  TabIndex        =   107
                  Top             =   810
                  Width           =   1800
               End
               Begin VB.Label LblScpcenvioreg 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H80000004&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   270
                  Left            =   1350
                  TabIndex        =   109
                  Top             =   1110
                  Width           =   1335
               End
               Begin VB.Label Label38 
                  AutoSize        =   -1  'True
                  Caption         =   "&Baixa :"
                  Height          =   195
                  Left            =   240
                  TabIndex        =   103
                  Top             =   510
                  Width           =   480
               End
               Begin VB.Label Label37 
                  AutoSize        =   -1  'True
                  Caption         =   "&Envio :"
                  Height          =   195
                  Left            =   240
                  TabIndex        =   101
                  Top             =   210
                  Width           =   495
               End
               Begin VB.Label Label36 
                  AutoSize        =   -1  'True
                  Caption         =   "&Cidade :"
                  Height          =   195
                  Left            =   240
                  TabIndex        =   105
                  Top             =   810
                  Width           =   585
               End
               Begin VB.Label LblScpcbaixareg 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H80000004&
                  BorderStyle     =   1  'Fixed Single
                  Height          =   270
                  Left            =   1350
                  TabIndex        =   111
                  Top             =   1410
                  Width           =   1335
               End
            End
            Begin VB.CommandButton CmdCmc7 
               Caption         =   "CMC-7"
               Height          =   795
               Left            =   7620
               Picture         =   "FrmCobDocCobr.frx":11664
               Style           =   1  'Graphical
               TabIndex        =   138
               Top             =   240
               Width           =   885
            End
            Begin VB.Label LblNomeCobDoc 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H000000FF&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H0080FFFF&
               Height          =   195
               Left            =   150
               TabIndex        =   140
               Top             =   630
               Width           =   5775
            End
            Begin VB.Label LblAlinea2Descricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2430
               TabIndex        =   58
               Top             =   870
               Width           =   1785
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Alínea:"
               Height          =   195
               Left            =   1455
               TabIndex        =   56
               Top             =   870
               Width           =   510
            End
            Begin VB.Label Label 
               AutoSize        =   -1  'True
               Caption         =   "Vr.Documento :"
               Height          =   195
               Left            =   8670
               TabIndex        =   63
               Top             =   540
               Width           =   1110
            End
            Begin VB.Label LblVrDocumento 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   270
               Left            =   8640
               TabIndex        =   64
               Top             =   810
               Width           =   1905
            End
            Begin VB.Label LblRegToll 
               AutoSize        =   -1  'True
               Caption         =   "[F1]-Cobrança  [F2]-Todos  [F3]-Últimos"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   240
               Left            =   2700
               TabIndex        =   124
               Top             =   300
               Width           =   4155
            End
            Begin VB.Label LblCobradorrenegociado 
               AutoSize        =   -1  'True
               Caption         =   "&Renegociado :"
               Height          =   195
               Left            =   4350
               TabIndex        =   59
               Top             =   870
               Width           =   1065
            End
            Begin VB.Label LblCobrador2 
               AutoSize        =   -1  'True
               Caption         =   "&Cobrador :"
               Height          =   195
               Left            =   150
               TabIndex        =   54
               Top             =   870
               Width           =   735
            End
            Begin VB.Label LblObservacao1 
               AutoSize        =   -1  'True
               Caption         =   "&Observação :"
               Height          =   195
               Left            =   6060
               TabIndex        =   65
               Top             =   960
               Width           =   975
            End
            Begin VB.Label LblObservacao 
               AutoSize        =   -1  'True
               Caption         =   "&Transferências :"
               Height          =   195
               Left            =   150
               TabIndex        =   61
               Top             =   1170
               Width           =   1155
            End
            Begin VB.Label LblFicha 
               AutoSize        =   -1  'True
               Caption         =   "&Ficha :"
               Height          =   195
               Left            =   4650
               TabIndex        =   52
               Top             =   300
               Width           =   495
            End
            Begin VB.Label LblRegistro 
               AutoSize        =   -1  'True
               Caption         =   "&Registro :"
               Height          =   195
               Left            =   150
               TabIndex        =   50
               Top             =   330
               Width           =   675
            End
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   9750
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
      Begin Crystal.CrystalReport ImprimirLpt 
         Left            =   10320
         Top             =   5430
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         Destination     =   1
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   3480
         Top             =   5220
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
               Picture         =   "FrmCobDocCobr.frx":11F2E
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":1224A
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":12566
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":12882
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":1315E
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":1347A
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":138CE
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":13D22
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":1403E
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCobDocCobr.frx":1435A
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10710
         TabIndex        =   143
         ToolTipText     =   "EFETIVAR"
         Top             =   5130
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCobDocCobr.frx":14676
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   131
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
            Key             =   "CmdFicha"
            Object.ToolTipText     =   "Impressão Direta"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdFichaOk"
            Object.ToolTipText     =   "Marcar Impressão das Fichas"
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
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCobDocCobr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim CartaoResponsavel As String
Dim Dba As Boolean
Dim Opcao As String
Dim OptCmc7 As Boolean
Dim Registro As String
Dim TblCobDoc As Recordset
Dim TblCobDocAux As Recordset
Dim TblCobDocCobr As Recordset
Dim TblCobDocCobrAux As Recordset
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    SQL = "SELECT Nome FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioOracle)
    Set TblUsu = AbreTabela.SqlSELECT(SQL)
    Nome = TblUsu("Nome")
    Set TblUsu = Nothing
    Dba = False: If InStr(Nome, "(DBA)") <> 0 Then Dba = True
    '****************************************************************************************************************************
    Ativa_Botao
    FraCmc7.Top = 120
    FraCmc7.Left = 60
    FraCmc7.Visible = False
    FraCliente.Top = 210
    FraCliente.Left = 7380
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    'SQL = " UPDATE  CobDoc D SET" + Chr(13)
    'SQL = SQL + "          D.Ficha = (SELECT C.Ficha FROM CobDocCobr C" + Chr(13)
    'SQL = SQL + "                      WHERE D.Registro = C.Registro" + Chr(13)
    'SQL = SQL + "                     )" + Chr(13)
    'SQL = SQL + " WHERE   D.Registro IN (SELECT Registro " + Chr(13)
    'SQL = SQL + "                        FROM (" + Chr(13)
    'SQL = SQL + "                              SELECT Registro,Ficha FROM CobDocCobr" + Chr(13)
    'SQL = SQL + "                              MINUS" + Chr(13)
    'SQL = SQL + "                              SELECT Registro,Ficha FROM CobDoc" + Chr(13)
    'SQL = SQL + "                              )" + Chr(13)
    'SQL = SQL + "                       )" + Chr(13)
    'AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Documentos em Cobrança"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Documentos em Cobrança"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    FraCliente.Visible = False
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
    TlbOpcoes.Buttons(8).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
    TlbOpcoes.Buttons(11).Enabled = True
    If Dba = False Then
        TlbOpcoes.Buttons(2).Enabled = False
    End If
    DoEvents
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
    Limpa_Campos
    Desativa_Campos
    CmdCmc7.Visible = False
    OptCmc7 = False
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(8).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    'Documentos
    TxtRegistro.Enabled = True
    TxtLoja.Enabled = True
    TxtCartao.Enabled = True
    TxtResponsavel.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtDocumento.Enabled = True
    TxtEspecie.Enabled = True
    TxtBanco.Enabled = True
    TxtAgencia.Enabled = True
    TxtNome.Enabled = True
    TxtObservacao.Enabled = True
    TxtEntrada.Enabled = True
    TxtEmissao.Enabled = True
    TxtVencimento.Enabled = True
    TxtPagamento.Enabled = True
    TxtValor.Enabled = True
    TxtCobrador.Enabled = True
    TxtAlinea.Enabled = True
    ' TxtEfetivado.Enabled = True
    ' TxtFinanceiro.Enabled = True
    ' TxtAlterado.Enabled = True
    'Cobranca
    TxtRegistroCobr.Enabled = True
    TxtFicha.Enabled = True
    TxtInclusao.Enabled = True
    TxtRemetidocomissao.Enabled = True
    TxtVisita1.Enabled = True
    TxtVisitaultima.Enabled = True
    TxtRetorno.Enabled = True
    TxtLiberacao.Enabled = True
    TxtRecebimento.Enabled = True
    TxtRecebimentovalor.Enabled = True
    TxtRecebimentoTaxa.Enabled = True
    TxtJuros.Enabled = True
    TxtScpcenvio.Enabled = True
    LblScpcenvioreg.Enabled = True
    TxtScpcbaixa.Enabled = True
    LblScpcbaixareg.Enabled = True
    TxtScpcCidade.Enabled = True
    TxtObservacaoCobr.Enabled = True
    TxtConsideracao.Enabled = True
    TxtCobrador2.Enabled = True
    TxtAlinea2.Enabled = True
    TxtCobradorrenegociado.Enabled = True
End Sub
Private Sub Desativa_Campos()
    'Documentos
    TxtRegistro.Enabled = False
    TxtLoja.Enabled = False
    TxtCartao.Enabled = False
    TxtResponsavel.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtDocumento.Enabled = False
    TxtEspecie.Enabled = False
    TxtBanco.Enabled = False
    TxtAgencia.Enabled = False
    TxtNome.Enabled = False
    TxtObservacao.Enabled = False
    TxtEntrada.Enabled = False
    TxtEmissao.Enabled = False
    TxtVencimento.Enabled = False
    TxtPagamento.Enabled = False
    TxtValor.Enabled = False
    TxtCobrador.Enabled = False
    TxtAlinea.Enabled = False
    TxtEfetivado.Enabled = False
    TxtFinanceiro.Enabled = False
    TxtAlterado.Enabled = False
    'Cobranca
    TxtRegistroCobr.Enabled = False
    TxtFicha.Enabled = False
    TxtInclusao.Enabled = False
    TxtRemetidocomissao.Enabled = False
    TxtVisita1.Enabled = False
    TxtVisitaultima.Enabled = False
    TxtRetorno.Enabled = False
    TxtLiberacao.Enabled = False
    TxtRecebimento.Enabled = False
    TxtRecebimentovalor.Enabled = False
    TxtRecebimentoTaxa.Enabled = False
    TxtJuros.Enabled = False
    TxtScpcenvio.Enabled = False
    ChkScpcenviook.Enabled = False
    LblScpcenvioreg.Enabled = False
    TxtScpcbaixa.Enabled = False
    ChkScpcbaixaok.Enabled = False
    LblScpcbaixareg.Enabled = False
    TxtScpcCidade.Enabled = False
    TxtObservacaoCobr.Enabled = False
    TxtConsideracao.Enabled = False
    TxtCobrador2.Enabled = False
    TxtAlinea2.Enabled = False
    TxtCobradorrenegociado.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM CobDoc WHERE Registro = " + AspTip + TblCobDocCobr("Registro") + AspTip
    Set TblCobDocAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCobDocAux("Registro"))) Then TxtRegistro = TblCobDocAux("Registro") Else TxtRegistro = ""
    If Not (IsNull(TblCobDocAux("Registro"))) Then TxtRegistroCobr = TblCobDocAux("Registro") Else TxtRegistroCobr = ""
    If Not (IsNull(TblCobDocAux("Loja"))) Then TxtLoja = TblCobDocAux("Loja") Else TxtLoja = ""
    If Not (IsNull(TblCobDocAux("Cartao"))) Then TxtCartao = TblCobDocAux("Cartao") Else TxtCartao = ""
    If Not (IsNull(TblCobDocAux("Responsavel"))) Then TxtResponsavel = TblCobDocAux("Responsavel") Else TxtResponsavel = ""
    If Not (IsNull(TblCobDocAux("CnpjCpf"))) Then TxtCnpjCpf = TblCobDocAux("CnpjCpf") Else TxtCnpjCpf = ""
    If Not (IsNull(TblCobDocAux("Documento"))) Then TxtDocumento = TblCobDocAux("Documento") Else TxtDocumento = ""
    If Not (IsNull(TblCobDocAux("Especie"))) Then TxtEspecie = TblCobDocAux("Especie") Else TxtEspecie = ""
    If Not (IsNull(TblCobDocAux("Banco"))) Then TxtBanco = TblCobDocAux("Banco") Else TxtBanco = ""
    If Not (IsNull(TblCobDocAux("Agencia"))) Then TxtAgencia = TblCobDocAux("Agencia") Else TxtAgencia = ""
    If Not (IsNull(TblCobDocAux("Nome"))) Then TxtNome = TblCobDocAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCobDocAux("Observacao"))) Then TxtObservacao = TblCobDocAux("Observacao") Else TxtObservacao = ""
    If Not (IsNull(TblCobDocAux("Entrada"))) Then TxtEntrada = TblCobDocAux("Entrada") Else TxtEntrada = ""
    If Not (IsNull(TblCobDocAux("Emissao"))) Then TxtEmissao = TblCobDocAux("Emissao") Else TxtEmissao = ""
    If Not (IsNull(TblCobDocAux("Vencimento"))) Then TxtVencimento = TblCobDocAux("Vencimento") Else TxtVencimento = ""
    If Not (IsNull(TblCobDocAux("Pagamento"))) Then TxtPagamento = TblCobDocAux("Pagamento") Else TxtPagamento = ""
    LblPgtoDv = TxtPagamento
    If Not (IsNull(TblCobDocAux("Valor"))) Then MascTip = "999999999999#,##": MascCpo = TblCobDocAux("Valor"): Mascara: TxtValor = MascRet: LblVrDocumento = MascRet
    If Not (IsNull(TblCobDocAux("Cobrador"))) Then TxtCobrador = TblCobDocAux("Cobrador") Else TxtCobrador = ""
    If Not (IsNull(TblCobDocAux("Cobrador"))) Then TxtCobrador2 = TblCobDocAux("Cobrador") Else TxtCobrador2 = ""
    If Not (IsNull(TblCobDocAux("Alinea"))) Then TxtAlinea = TblCobDocAux("Alinea") Else TxtAlinea = "00"
    If Not (IsNull(TblCobDocAux("Alinea"))) Then TxtAlinea2 = TblCobDocAux("Alinea") Else TxtAlinea2 = "00"
    If Not (IsNull(TblCobDocAux("Efetivado"))) Then TxtEfetivado = TblCobDocAux("Efetivado") Else TxtEfetivado = ""
    If Not (IsNull(TblCobDocAux("Financeiro"))) Then TxtFinanceiro = TblCobDocAux("Financeiro") Else TxtFinanceiro = ""
    If Not (IsNull(TblCobDocAux("Alterado"))) Then TxtAlterado = TblCobDocAux("Alterado") Else TxtAlterado = ""
    If Not (IsNull(TblCobDocAux("Liberacao"))) Then TxtLiberacao = TblCobDocAux("Liberacao") Else TxtLiberacao = ""
    DescricaoCartao
    DescricaoResponsavel
    DescricaoCobrador
    DescricaoAlinea
    DescricaoAlinea2
    DescricaoScpcCidade
    Registro = TxtRegistro
    On Error Resume Next
    SQL = "SELECT * FROM CobDocCobr WHERE Registro = " + AspTip + TblCobDocCobr("Registro") + AspTip
    Set TblCobDocCobrAux = AbreTabela.SqlSELECT(SQL)
    If TblCobDocCobrAux.EOF Then Exit Sub
    If Not (IsNull(TblCobDocCobrAux("Ficha"))) Then TxtFicha = TblCobDocCobrAux("Ficha") Else TxtFicha = ""
    If Not (IsNull(TblCobDocCobrAux("Inclusao"))) Then TxtInclusao = TblCobDocCobrAux("Inclusao") Else TxtInclusao = ""
    If Not (IsNull(TblCobDocCobrAux("Remetidocomissao"))) Then TxtRemetidocomissao = TblCobDocCobrAux("Remetidocomissao") Else TxtRemetidocomissao = ""
    If Not (IsNull(TblCobDocCobrAux("Visita1"))) Then TxtVisita1 = TblCobDocCobrAux("Visita1") Else TxtVisita1 = ""
    If Not (IsNull(TblCobDocCobrAux("Visitaultima"))) Then TxtVisitaultima = TblCobDocCobrAux("Visitaultima") Else TxtVisitaultima = ""
    If Not (IsNull(TblCobDocCobrAux("Retorno"))) Then TxtRetorno = TblCobDocCobrAux("Retorno") Else TxtRetorno = ""
    If Not (IsNull(TblCobDocCobrAux("Recebimento"))) Then TxtRecebimento = TblCobDocCobrAux("Recebimento") Else TxtRecebimento = ""
    If Not (IsNull(TblCobDocCobrAux("Recebimentovalor"))) Then MascTip = "999999999999#,##": MascCpo = TblCobDocCobrAux("Recebimentovalor"): Mascara: TxtRecebimentovalor = MascRet Else TxtRecebimentovalor = ""
    If Not (IsNull(TblCobDocCobrAux("RecebimentoTaxa"))) Then MascTip = "999999999999#,##": MascCpo = TblCobDocCobrAux("RecebimentoTaxa"): Mascara: TxtRecebimentoTaxa = MascRet Else TxtRecebimentoTaxa = ""
    If Not (IsNull(TblCobDocCobrAux("Juros"))) Then MascTip = "999999999999#,##": MascCpo = TblCobDocCobrAux("Juros"): Mascara: TxtJuros = MascRet Else TxtJuros = ""
    If Not (IsNull(TblCobDocCobrAux("Scpcenvio"))) Then TxtScpcenvio = TblCobDocCobrAux("Scpcenvio") Else TxtScpcenvio = ""
    If Not (IsNull(TblCobDocCobrAux("Scpcenviook"))) Then
        If TblCobDocCobrAux("Scpcenviook") = "X" Then ChkScpcenviook.Value = 1 Else ChkScpcenviook.Value = 0
    End If
    If Not (IsNull(TblCobDocCobrAux("Scpcenvioreg"))) Then LblScpcenvioreg.Caption = TblCobDocCobrAux("Scpcenvioreg") Else LblScpcenvioreg.Caption = ""
    If Not (IsNull(TblCobDocCobrAux("Scpcbaixa"))) Then TxtScpcbaixa = TblCobDocCobrAux("Scpcbaixa") Else TxtScpcbaixa = ""
    If Not (IsNull(TblCobDocCobrAux("Scpcbaixaok"))) Then
        If TblCobDocCobrAux("Scpcbaixaok") = "X" Then ChkScpcbaixaok.Value = 1 Else ChkScpcbaixaok.Value = 0
    End If
    If Not (IsNull(TblCobDocCobrAux("Scpcbaixareg"))) Then LblScpcbaixareg.Caption = TblCobDocCobrAux("Scpcbaixareg") Else LblScpcbaixareg.Caption = ""
    If Not (IsNull(TblCobDocCobrAux("Scpccidade"))) Then TxtScpcCidade = TblCobDocCobrAux("Scpccidade") Else TxtScpcCidade = ""
    If Not (IsNull(TblCobDocCobrAux("ObservacaoCobr"))) Then TxtObservacaoCobr = TblCobDocCobrAux("ObservacaoCobr") Else TxtObservacaoCobr = ""
    If Not (IsNull(TblCobDocCobrAux("Consideracao"))) Then TxtConsideracao = TblCobDocCobrAux("Consideracao") Else TxtConsideracao = ""
    If Not (IsNull(TblCobDocCobrAux("Cobradorrenegociado"))) Then TxtCobradorrenegociado = TblCobDocCobrAux("Cobradorrenegociado") Else TxtCobradorrenegociado = ""
    '****************************************************************************************************************************
    If LblCartaoDescricao = "INCLUIDO DIRETAMENTE PELO SISTEMA" Then
        SQL = "SELECT * FROM CadCliente WHERE Cartao = " + AspTip + TxtResponsavel + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        RespCartao = TblCons("Cartao")
        RespNome = TblCons("Nome")
        RespCep = TblCons("Cep")
        RespEndereco = TblCons("Endereco")
        RespNumero = TblCons("Numero")
        RespBairro = TblCons("Bairro")
        RespFone = TblCons("Fone")
        Set TblCons = Nothing
        SQL = "UPDATE CadCliente SET " + Chr(13)
        SQL = SQL + " Cep = " + AspTip + RespCep + AspTip + ","
        SQL = SQL + " Endereco = " + AspTip + RespEndereco + AspTip + ","
        SQL = SQL + " Numero = " + AspTip + RespNumero + AspTip + ","
        SQL = SQL + " Bairro = " + AspTip + RespBairro + AspTip + ","
        SQL = SQL + " Fone = " + AspTip + RespFone + AspTip + ","
        SQL = SQL + " Observacao = " + AspTip + "Endereco do Cartao Responsavel :" + RespCartao + "-" + RespNome + AspTip + ","
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + "UltimaAlteracao = " + MascRetSql
        SQL = SQL + Chr(13) + "WHERE Cartao = " + MSqlStr(TxtCartao)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Emissao) AS Emissao, SUM(ABS(Valor)) AS Valor FROM  CobDoc "
    SQL = SQL + " WHERE Ficha = " + MSqlStr(TxtFicha)
    SQL = SQL + " AND Especie = " + MSqlStr(UCase("RC"))
    Set TblConsDocRc = AbreTabela.SqlSELECT(SQL)
    LblValorRc = MFormat(TblConsDocRc("Valor"), "99999999#,##")
    LblEmissaoRc = MFormat(TblConsDocRc("Emissao"), "##/##/####")
    Set TblConsDocRc = Nothing
    '****************************************************************************************************************************
    LblValorBase = MFormat(MVal(LblVrDocumento) - MVal(LblValorRc), "99999999#,##")
    '****************************************************************************************************************************
    Registro = TxtRegistro
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    If MVal(TxtRecebimentoTaxa) > 1000 Then TxtRecebimentoTaxa = "0"
    If MVal(TxtJuros) = 0 Then TxtJuros = "0"
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ficha": CpoTxt(NCpo) = TxtFicha: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Inclusao": CpoTxt(NCpo) = TxtInclusao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Remetidocomissao": CpoTxt(NCpo) = TxtRemetidocomissao: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Visita1": CpoTxt(NCpo) = TxtVisita1: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Visitaultima": CpoTxt(NCpo) = TxtVisitaultima: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Retorno": CpoTxt(NCpo) = TxtRetorno: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Recebimento": CpoTxt(NCpo) = TxtRecebimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Recebimentovalor": CpoTxt(NCpo) = TxtRecebimentovalor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "RecebimentoTaxa": CpoTxt(NCpo) = TxtRecebimentoTaxa: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Juros": CpoTxt(NCpo) = TxtJuros: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Scpcenvio": CpoTxt(NCpo) = TxtScpcenvio: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Scpcenviook": CpoTxt(NCpo) = TxtScpcenviook: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Scpcenvioreg": CpoTxt(NCpo) = TxtScpcenvioreg: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Scpcbaixa": CpoTxt(NCpo) = TxtScpcbaixa: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Scpcbaixaok": CpoTxt(NCpo) = TxtScpcbaixaok: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Scpcbaixareg": CpoTxt(NCpo) = TxtScpcbaixareg: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Scpccidade": CpoTxt(NCpo) = TxtScpcCidade: CpoMas(NCpo) = "A25"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cobradorrenegociado": CpoTxt(NCpo) = TxtCobradorrenegociado: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Consideracao": CpoTxt(NCpo) = TxtConsideracao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoCobr": CpoTxt(NCpo) = TxtObservacaoCobr: CpoMas(NCpo) = "A255"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        SQL = "UPDATE CobDoc SET Ficha = NULL WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = "DELETE FROM CobDocCobr WHERE Registro = " + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO CobDocCobr(" + Chr(13)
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
        Screen.MousePointer = 0
        ImprimeFicha
        GoTo 1000
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CobDocCobr SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
1000
        '***************************************** AJUSTA COBDOC ****************************************************************
        SQL = "UPDATE CobDoc SET " + Chr(13)
        SQL = SQL + " Ficha = " + MSqlStr(TxtFicha) + " ,"
        If TxtEspecie = "CH" Or TxtEspecie = "D1" Then
            SQL = SQL + " Especie= " + MSqlStr("DV") + " ,"
        End If
        If Opcao = "I" Then
            TxtPagamento = ""
            TxtLiberacao = ""
            SQL = SQL + " Pagamento  = Null  ,"
            SQL = SQL + " Liberacao  = Null  ,"
            MascMsg = "Nao": MascTip = "##/##/####": MascCpo = TblWorkEmp("Data"): Mascara
            SQL = SQL + " Entrada  = " + MascRetSql + " ,"
        End If
        SQL = SQL + " Cobrador = " + AspTip + TxtCobrador2 + AspTip + " ,"
        SQL = SQL + " Alinea = " + AspTip + TxtAlinea2 + AspTip
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(CDate(Date)): Mascara
        SQL = SQL + ", Alterado = " + MascRetSql
        SQL = SQL + Chr(13) + "WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
    If CaminhoCliente = "MIALICH" Then
        SQL = "SELECT Tipo, Historico FROM CadCliente " + Chr(13)
        SQL = SQL + " WHERE Cartao=" + MSqlStr(TxtCartao)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Tipo = TblCons("Tipo")
        If Not (IsNull(TblCons("Historico"))) Then
            Historico = TblCons("Historico")
        Else
            Historico = ""
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        Historico = Left("TIPO ANT:" + Tipo + "/" + UsuarioOracle + " " + Historico + " ", 255)
        '************************************************************************************************************************
        SQL = "UPDATE CadCliente SET " + Chr(13)
        SQL = SQL + " Historico = " + AspTip + Historico + AspTip + "," + Chr(13)
        SQL = SQL + " Tipo = " + AspTip + "00" + AspTip + "," + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
        SQL = SQL + " UltimaAlteracao = " + MascRetSql + Chr(13)
        SQL = SQL + " WHERE Cartao=" + MSqlStr(TxtCartao)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
End Sub
Private Sub DescricaoAlinea()
    On Error Resume Next
    SQL = "SELECT * FROM CobAlinea WHERE Codigo = " + AspTip + TxtAlinea + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAlineaDescricao.Caption = TblCons("Nome")
    Else
        LblAlineaDescricao.Caption = ""
        If TxtAlinea <> "" Then
            MsgBox "NÃO Cadastrado", vbExclamation, "Atenção !!!"
            TxtAlinea.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub DescricaoCartao()
    On Error Resume Next
    If Val(TxtCartao) = 0 Then
        LblCartaoDescricao.Caption = "DOCUMENTO DE CLIENTE SEM CARTÃO"
        Exit Sub
    End If
    SQL = "SELECT * FROM CadCliente WHERE Cartao = " + MSqlStr(TxtCartao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtResponsavel = TxtCartao
        LblResponsavelDescricao.Caption = TblCons("Nome")
        TxtCnpjCpf = TblCons("CgcCpf")
        TxtNome = TblCons("Nome")
        LblCartaoDescricao.Caption = TblCons("Nome")
    Else
        LblCartaoDescricao.Caption = ""
        If TxtCartao <> "" Then
            MsgBox "NÃO Cadastrado", vbExclamation, "Atenção !!!"
            TxtCartao.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub DescricaoCobrador()
    On Error Resume Next
    SQL = "SELECT * FROM CobCobrador WHERE Codigo = " + AspTip + TxtCobrador + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCobradorDescricao.Caption = TblCons("Nome")
    Else
        LblCobradorDescricao.Caption = ""
        If TxtCobrador <> "" Then
            MsgBox "NÃO Cadastrado", vbExclamation, "Atenção !!!"
            TxtCobrador.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub DescricaoResponsavel()
    On Error Resume Next
    If (Opcao = "I" Or Opcao = "A") And TxtResponsavel <> "" And Val(TxtResponsavel) = 0 Then
        MsgBox "Obrigatório existir um cliente responsável", vbCritical, "Atenção !!!"
        TxtResponsavel.SetFocus
        Exit Sub
    End If
    SQL = "SELECT * FROM CadCliente WHERE Cartao = " + AspTip + TxtResponsavel + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblResponsavelDescricao.Caption = TblCons("Nome")
    Else
        LblResponsavelDescricao.Caption = ""
        If TxtResponsavel <> "" Then
            MsgBox "NÃO Cadastrado", vbExclamation, "Atenção !!!"
            TxtResponsavel.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Limpa_Campos()
    LblRegToll.Visible = False: TxtFicha.Visible = True
    'Documentos
    LblVrDocumento = ""
    TxtRegistro = ""
    TxtLoja = ""
    TxtCartao = ""
    TxtResponsavel = ""
    TxtCnpjCpf = ""
    TxtDocumento = ""
    TxtEspecie = ""
    TxtBanco = ""
    TxtAgencia = ""
    TxtNome = ""
    TxtObservacao = ""
    TxtEntrada = ""
    TxtEmissao = ""
    TxtVencimento = ""
    TxtPagamento = ""
    TxtValor = ""
    TxtCobrador = ""
    TxtAlinea = ""
    TxtEfetivado = ""
    TxtFinanceiro = ""
    TxtAlterado = ""
    LblCartaoDescricao.Caption = ""
    LblResponsavelDescricao.Caption = ""
    LblCobradorDescricao.Caption = ""
    LblAlineaDescricao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
    'Cobranca
    LblNomeCobDoc = ""
    TxtRegistroCobr = ""
    TxtFicha = ""
    TxtInclusao = ""
    TxtRemetidocomissao = ""
    TxtVisita1 = ""
    TxtVisitaultima = ""
    TxtRetorno = ""
    LblPgtoDv = ""
    TxtLiberacao = ""
    TxtRecebimento = ""
    TxtRecebimentovalor = ""
    TxtRecebimentoTaxa = ""
    TxtJuros = ""
    TxtScpcenvio = ""
    ChkScpcenviook.Value = False
    LblScpcenvioreg.Caption = ""
    TxtScpcbaixa = ""
    ChkScpcbaixaok.Value = False
    LblScpcbaixareg.Caption = ""
    TxtScpcCidade = ""
    TxtObservacaoCobr = ""
    TxtConsideracao = ""
    TxtCobrador2 = ""
    TxtAlinea2 = ""
    LblAlinea2Descricao.Caption = ""
    TxtCobradorrenegociado = ""
    LblDescricaoScpcCidade = ""
    LblValorRc = ""
    LblEmissaoRc = ""
    LblValorBase = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    Tabulacao.Tab = 1
    If TxtRegistro = "" Then TxtRegistroCobr.SetFocus: Exit Sub
    If TxtFicha = "" Then TxtFicha.SetFocus: Exit Sub
    If TxtInclusao = "" Then TxtInclusao.SetFocus: Exit Sub
    If TxtRemetidocomissao = "" Then TxtRemetidocomissao.SetFocus: Exit Sub
    '    If TxtVisita1 = "" Then TxtVisita1.SetFocus: Exit Sub
    '    If TxtVisitaultima = "" Then TxtVisitaultima.SetFocus: Exit Sub
    '    If TxtRetorno = "" Then TxtRetorno.SetFocus: Exit Sub
    '    If TxtLiberacao = "" Then TxtLiberacao.SetFocus: Exit Sub
    '    If TxtRecebimento = "" Then TxtRecebimento.SetFocus: Exit Sub
    '    If TxtRecebimentovalor = "" Then TxtRecebimentovalor.SetFocus: Exit Sub
    '    If TxtRecebimentoTaxa = "" Then TxtRecebimentoTaxa.SetFocus: Exit Sub
    '    If TxtJuros = "" Then TxtJuros.SetFocus: Exit Sub
    '    If TxtScpcenvio = "" Then TxtScpcenvio.SetFocus: Exit Sub
    '    If TxtScpcenviook = "" Then TxtScpcenviook.SetFocus: Exit Sub
    '    If TxtScpcbaixa = "" Then TxtScpcbaixa.SetFocus: Exit Sub
    '    If TxtScpcbaixaok = "" Then TxtScpcbaixaok.SetFocus: Exit Sub
    '    If TxtScpccidade = "" Then TxtScpccidade.SetFocus: Exit Sub
    '    If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    '    If TxtConsideracao = "" Then TxtConsideracao.SetFocus: Exit Sub
    If TxtCobrador2 = "" Then TxtCobrador2.SetFocus: Exit Sub
    If TxtAlinea2 = "" Then TxtAlinea2.SetFocus: Exit Sub
    '    If TxtCobradorrenegociado = "" Then TxtCobradorrenegociado.SetFocus: Exit Sub
    If Opcao = "L" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CobFicha.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.SelectionFormula = "{CobDocCobr.Ficha} = " + Chr(34) + TxtFicha + Chr(34)
        Imprimir.WindowTitle = "Emissão da Ficha de Cobrança"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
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
        Ativa_Campos
        Limpa_Campos
        Tabulacao.Tab = 1
        CmdCmc7.Visible = True
        CmdCmc7.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        Tabulacao.Tab = 1
        TxtRegistroCobr.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        Tabulacao.Tab = 1
        TxtRegistroCobr.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        Tabulacao.Tab = 1
        TxtRegistroCobr.SetFocus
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
        OptRegistro.Visible = True
        OptNome.Visible = True
        Navega.Visible = True
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = "SELECT Registro FROM CobDocCobr ORDER BY Registro"
        Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
        TblCobDocCobr.MoveFirst
        Screen.MousePointer = 0
        Navega.Max = PSqlCount(SQL)
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Opcao = "L"
        Desativa_Botao
        Gravar.Caption = "&Imprimir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        Tabulacao.Tab = 1
        TxtRegistroCobr.SetFocus
    End If
    If Button.Key = "CmdFicha" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CobFicha.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.SelectionFormula = "IsNull({CobDocCobr.FichaOk})"
        Imprimir.WindowTitle = "Emissão da Ficha de Cobrança"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdFichaOk" Then
        Ms = "MARCAR AS FICHAS PARA NÃO SAIR NOVAMENTE NO PRÓXIMO LOTE" + Chr(13) + Chr(13)
        Ms = Ms + "APÓS MARCADO SUA EMISSÃO SOMENTE SERÁ INDIVIDUAL..."
        Msg = MsgBox(Ms, vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            SQL = "UPDATE CobDocCobr SET " + Chr(13)
            SQL = SQL + " FichaOk = " + MSqlStr("X") + Chr(13)
            SQL = SQL + " WHERE FichaOk Is Null"
            AbreTabela.SqlSELECT (SQL)
        End If
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCobDocCobr.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CobDocCobr WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
            If Not (TblCobDocCobr.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                Tabulacao.Tab = 1
                TxtRegistroCobr.SetFocus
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
    OptRegistro_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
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
    Tabulacao.Tab = 1
    If Opcao = "I" Then
        If OptCmc7 = False Then
            CmdCmc7.SetFocus
        Else
            FraCmc7.Visible = True
            TxtLeitor.SetFocus
            TxtLeitor = ""
            OptCmc7 = True
        End If
    Else
        TxtRegistroCobr.SetFocus
    End If
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCobDocCobr.MoveFirst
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
    If TblCobDocCobr.BOF Then Exit Sub
    TblCobDocCobr.MovePrevious
    If TblCobDocCobr.BOF Then Exit Sub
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
    If TblCobDocCobr.EOF Then Exit Sub
    TblCobDocCobr.MoveNext
    If TblCobDocCobr.EOF Then Exit Sub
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
    TblCobDocCobr.MoveLast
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
    TblCobDocCobr.MoveFirst
    TblCobDocCobr.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Registro FROM CobDocCobr ORDER BY Registro"
    Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
    TblCobDocCobr.MoveFirst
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
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT Registro FROM CobDocCobr ORDER BY Nome"
    Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
    TblCobDocCobr.MoveFirst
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
Private Sub TxtRegistroCobr_GotFocus()
    MensStatusBar "[F1]-Grid"
    LblRegToll.Visible = True
    TxtFicha.Visible = False
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistroCobr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistroCobr = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroCobr
        FrmGridCobDocCobr.Show
    End If
    If KeyCode = vbKeyF2 Then
        TxtRegistroCobr = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroCobr
        Transfer = ""
        FrmGridCobDoc.Show
    End If
    If KeyCode = vbKeyF3 Then
        TxtRegistroCobr = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroCobr
        FrmGridCobDocUlt.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegistroCobr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TxtCobrador2.SetFocus
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistroCobr_LostFocus()
    TxtRegistroCobr.BackColor = &H80000005
    MensStatusBar ""
    LblRegToll.Visible = False
    TxtFicha.Visible = True
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRegistroCobr = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRegistroCobr = "" Then Exit Sub
    MascTip = "##########": MascCpo = TxtRegistroCobr: Mascara: TxtRegistroCobr = MascRet
    If Opcao = "I" Then
        SQL = "SELECT Registro FROM CobDoc WHERE Registro = " + AspTip + TxtRegistroCobr + AspTip
        Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
        If Not (TblCobDocCobr.EOF) Then
            Ler_Tabela
            If MVal(TxtAlinea2) = 0 Then TxtAlinea2 = "12"
        Else
            MsgBox "Documento NÃO Cadastrado!", vbInformation, "Atenção !!!"
            Limpa_Campos
            Tabulacao.Tab = 1
            TxtRegistroCobr.SetFocus
            Exit Sub
        End If
    End If
    SQL = "SELECT Registro FROM CobDocCobr WHERE Registro = " + AspTip + TxtRegistroCobr + AspTip
    Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
    If Not (TblCobDocCobr.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            Tabulacao.Tab = 1
            TxtRegistroCobr.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "L" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Botao_Gravar
            Exit Sub
        End If
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "L" Or Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "NÃO Cadastrado", vbInformation, "Atenção !!!"
            Tabulacao.Tab = 1
            TxtRegistroCobr.SetFocus
            Exit Sub
        End If
        ClienteDireto
    End If
End Sub
Private Sub ClienteDireto()
    SQL = "SELECT Nome,CartaoAtivo, Tipo  FROM CadCliente WHERE Cartao  IN (SELECT Cartao FROM CobDoc WHERE Registro = " + AspTip + TxtRegistro + AspTip + ")"
    SQL = SQL + " AND INSTR(Nome,'INCLUIDO DIRETAMENTE PELO SISTEMA') = 0"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        LblNomeCobDoc = TblCons("Nome")
    Else
        If Left(Trim(LblNomeCobDoc), 20) = "INCLUIDO DIRETAMENTE" Or LblNomeCobDoc = "" Then
            LblCartaoDir = TxtCartao
            TxtNomeDir = LblCartaoDescricao
            FraCliente.Visible = True
            TxtNomeDir.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNomeDir_GotFocus()
    TxtNomeDir.SelStart = 0
    TxtNomeDir.SelLength = Len(TxtNomeDir)
    TxtNomeDir.BackColor = &H80000016
End Sub
Private Sub TxtNomeDir_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        FraCliente.Visible = False
        AjustaCliente
        TxtCobrador2.SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNomeDir_LostFocus()
    TxtNomeDir.BackColor = &H80000005
    If Left(TxtNomeDir, 1) < "A" Or Left(TxtNomeDir, 1) > "Z" Then
        MsgBox "OBRIGATORIO COMEÇAR ENTRE (A e Z) ...", vbExclamation, "Atenção !!!"
        TxtNomeDir.SetFocus: Exit Sub
    End If
    LblNomeCobDoc = TxtNomeDir
    DoEvents
End Sub
Private Sub AjustaCliente()
    '********************************************* AJUSTA CADCLIENTE ************************************************************
    SQL = "UPDATE CadCliente SET " + Chr(13)
    SQL = SQL + " Nome = " + AspTip + Left(TxtNomeDir, 40) + AspTip
    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Format(Date, "DDMMYYYY")): Mascara
    SQL = SQL + ", UltimaAlteracao = " + MascRetSql
    SQL = SQL + Chr(13) + "WHERE Cartao=" + MSqlStr(TxtCartao)
    SQL = SQL + Chr(13) + " AND  Nome <> " + AspTip + TxtNomeDir + AspTip
    AbreTabela.SqlSELECT (SQL)
    '********************************************* AJUSTA DOCUMENTO *************************************************************
    SQL = "UPDATE CobDoc SET " + Chr(13)
    SQL = SQL + " Nome = " + AspTip + Left(TxtNomeDir, 30) + AspTip
    SQL = SQL + Chr(13) + " WHERE Cartao = " + MSqlStr(TxtCartao)
    SQL = SQL + Chr(13) + " AND  Nome <> " + AspTip + TxtNomeDir + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblNomeCobDoc = TxtNomeDir
    DoEvents
    '****************************************************************************************************************************
    DescricaoCartao
    DescricaoResponsavel
End Sub
Private Sub TxtFicha_GotFocus()
    TxtFicha.SelStart = 0
    TxtFicha.SelLength = Len(TxtFicha)
    TxtFicha.BackColor = &H80000016
End Sub
Private Sub TxtFicha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFicha_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFicha_LostFocus()
    If Len(TxtFicha) <> 0 Then
        MascTip = "######": MascCpo = TxtFicha: Mascara: TxtFicha = MascRet
    End If
    TxtFicha.BackColor = &H80000005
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
    If Len(TxtInclusao) <> 0 Then
        Set Foco = Me.TxtInclusao
        MascTip = "##/##/####": MascCpo = TxtInclusao: Mascara: TxtInclusao = MascRet
    End If
End Sub
Private Sub TxtRemetidocomissao_GotFocus()
    If Opcao = "I" And (TxtRemetidocomissao = "" Or Val(TxtRemetidocomissao) = 0) Then
        TxtRemetidocomissao = CStr(TblWorkEmp("Data"))
    End If
    TxtRemetidocomissao.SelStart = 0
    TxtRemetidocomissao.SelLength = Len(TxtRemetidocomissao)
    TxtRemetidocomissao.BackColor = &H80000016
End Sub
Private Sub TxtRemetidocomissao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRemetidocomissao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If Opcao <> "I" Then
        SendKeys "{TAB}"
        Exit Sub
    Else
        Botao_Gravar
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRemetidocomissao_LostFocus()
    TxtRemetidocomissao.BackColor = &H80000005
    If Len(TxtRemetidocomissao) <> 0 Then
        Set Foco = Me.TxtRemetidocomissao
        MascTip = "##/##/####": MascCpo = TxtRemetidocomissao: Mascara: TxtRemetidocomissao = MascRet
    End If
End Sub
Private Sub TxtVisita1_GotFocus()
    If Opcao = "I" And (TxtVisita1 = "" Or Val(TxtVisita1) = 0) Then
        TxtVisita1 = CStr(TblWorkEmp("Data"))
    End If
    TxtVisita1.SelStart = 0
    TxtVisita1.SelLength = Len(TxtVisita1)
    TxtVisita1.BackColor = &H80000016
End Sub
Private Sub TxtVisita1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVisita1_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVisita1_LostFocus()
    TxtVisita1.BackColor = &H80000005
    If Len(TxtVisita1) <> 0 Then
        Set Foco = Me.TxtVisita1
        MascTip = "##/##/####": MascCpo = TxtVisita1: Mascara: TxtVisita1 = MascRet
    End If
End Sub
Private Sub TxtVisitaultima_GotFocus()
    If Opcao = "I" And (TxtVisitaultima = "" Or Val(TxtVisitaultima) = 0) Then
        TxtVisitaultima = CStr(TblWorkEmp("Data"))
    End If
    TxtVisitaultima.SelStart = 0
    TxtVisitaultima.SelLength = Len(TxtVisitaultima)
    TxtVisitaultima.BackColor = &H80000016
End Sub
Private Sub TxtVisitaultima_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVisitaultima_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVisitaultima_LostFocus()
    TxtVisitaultima.BackColor = &H80000005
    If Len(TxtVisitaultima) <> 0 Then
        Set Foco = Me.TxtVisitaultima
        MascTip = "##/##/####": MascCpo = TxtVisitaultima: Mascara: TxtVisitaultima = MascRet
    End If
End Sub
Private Sub TxtRetorno_GotFocus()
    If Opcao = "I" And (TxtRetorno = "" Or Val(TxtRetorno) = 0) Then
        TxtRetorno = CStr(TblWorkEmp("Data"))
    End If
    TxtRetorno.SelStart = 0
    TxtRetorno.SelLength = Len(TxtRetorno)
    TxtRetorno.BackColor = &H80000016
End Sub
Private Sub TxtRetorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRetorno_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRetorno_LostFocus()
    TxtRetorno.BackColor = &H80000005
    If Len(TxtRetorno) <> 0 Then
        Set Foco = Me.TxtRetorno
        MascTip = "##/##/####": MascCpo = TxtRetorno: Mascara: TxtRetorno = MascRet
    End If
End Sub
Private Sub TxtLiberacao_GotFocus()
    If Opcao = "I" And (TxtLiberacao = "" Or Val(TxtLiberacao) = 0) Then
        TxtLiberacao = CStr(TblWorkEmp("Data"))
    End If
    TxtLiberacao.SelStart = 0
    TxtLiberacao.SelLength = Len(TxtLiberacao)
    TxtLiberacao.BackColor = &H80000016
End Sub
Private Sub TxtLiberacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLiberacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLiberacao_LostFocus()
    TxtLiberacao.BackColor = &H80000005
    If Len(TxtLiberacao) <> 0 Then
        Set Foco = Me.TxtLiberacao
        MascTip = "##/##/####": MascCpo = TxtLiberacao: Mascara: TxtLiberacao = MascRet
    End If
End Sub
Private Sub TxtRecebimento_GotFocus()
    If Opcao = "I" And (TxtRecebimento = "" Or Val(TxtRecebimento) = 0) Then
        TxtRecebimento = CStr(TblWorkEmp("Data"))
    End If
    TxtRecebimento.SelStart = 0
    TxtRecebimento.SelLength = Len(TxtRecebimento)
    TxtRecebimento.BackColor = &H80000016
End Sub
Private Sub TxtRecebimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRecebimento_KeyPress(KeyAscii As Integer)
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
Private Sub TxtRecebimento_LostFocus()
    TxtRecebimento.BackColor = &H80000005
    If Len(TxtRecebimento) <> 0 Then
        Set Foco = Me.TxtRecebimento
        MascTip = "##/##/####": MascCpo = TxtRecebimento: Mascara: TxtRecebimento = MascRet
    End If
End Sub
Private Sub CmdIgual_Click()
    TxtRecebimento = TblWorkEmp("Data")
End Sub
Private Sub CmdCalcJuros_Click()
    Call CalcularJurosDV(Me, Registro)
End Sub
Private Sub CmdVisualizarCalcJuros_Click()
    If Registro = "" Then Exit Sub
    FrmReadMe.Show
End Sub
Private Sub CmdTaxa_Click()
    TxtRecebimentovalor = MVal(LblValorBase) + MVal(TxtJuros) + MVal(TxtRecebimentoTaxa)
    MascTip = "999999999999#,##": MascCpo = TxtRecebimentovalor: Mascara: TxtRecebimentovalor = MascRet
End Sub
Private Sub TxtRecebimentovalor_GotFocus()
    TxtRecebimentovalor.SelStart = 0
    TxtRecebimentovalor.SelLength = Len(TxtRecebimentovalor)
    TxtRecebimentovalor.BackColor = &H80000016
End Sub
Private Sub TxtRecebimentovalor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRecebimentovalor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecebimentovalor_LostFocus()
    TxtRecebimentovalor.BackColor = &H80000005
    If Len(TxtRecebimentovalor) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtRecebimentovalor: Mascara: TxtRecebimentovalor = MascRet
    End If
End Sub
Private Sub TxtRecebimentoTaxa_GotFocus()
    TxtRecebimentoTaxa.SelStart = 0
    TxtRecebimentoTaxa.SelLength = Len(TxtRecebimentoTaxa)
    TxtRecebimentoTaxa.BackColor = &H80000016
End Sub
Private Sub TxtRecebimentoTaxa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRecebimentoTaxa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecebimentoTaxa_LostFocus()
    TxtRecebimentoTaxa.BackColor = &H80000005
    If Len(TxtRecebimentoTaxa) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtRecebimentoTaxa: Mascara: TxtRecebimentoTaxa = MascRet
        If MVal(TxtRecebimentoTaxa) > 1000 Then
            MsgBox "Verifique o valor da taxa" + Chr(13) + "provavelmente incorreto ... ", vbExclamation, "Atenção !!!"
        End If
    End If
End Sub
Private Sub TxtJuros_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If TxtRecebimento = "" Then Exit Sub
    If TxtVencimento = "" Then Exit Sub
    Dias = CDate(TxtRecebimento) - CDate(TxtVencimento)
    VlrJuros = MVal(TxtValor) * PerJurosDv / 100 / 30 * Dias
    TxtJuros.ToolTipText = "ATRASO EM " + CStr(Dias) + " Dias a " + CStr(PerJurosDv) + " % ao mês"
End Sub
Private Sub TxtJuros_GotFocus()
    TxtJuros.SelStart = 0
    TxtJuros.SelLength = Len(TxtJuros)
    TxtJuros.BackColor = &H80000016
End Sub
Private Sub TxtJuros_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtJuros_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtJuros_LostFocus()
    TxtJuros.BackColor = &H80000005
    If Len(TxtJuros) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtJuros: Mascara: TxtJuros = MascRet
        If MVal(TxtJuros) > 1000 Then
            MsgBox "Verifique o valor da taxa" + Chr(13) + "provavelmente incorreto ... ", vbExclamation, "Atenção !!!"
        End If
    End If
End Sub
Private Sub TxtScpcenvio_GotFocus()
    If Opcao = "I" And (TxtScpcenvio = "" Or Val(TxtScpcenvio) = 0) Then
        TxtScpcenvio = CStr(TblWorkEmp("Data"))
    End If
    TxtScpcenvio.SelStart = 0
    TxtScpcenvio.SelLength = Len(TxtScpcenvio)
    TxtScpcenvio.BackColor = &H80000016
End Sub
Private Sub TxtScpcenvio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtScpcenvio_KeyPress(KeyAscii As Integer)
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
Private Sub TxtScpcenvio_LostFocus()
    TxtScpcenvio.BackColor = &H80000005
    If Len(TxtScpcenvio) <> 0 Then
        Set Foco = Me.TxtScpcenvio
        MascTip = "##/##/####": MascCpo = TxtScpcenvio: Mascara: TxtScpcenvio = MascRet
    End If
End Sub
Private Sub TxtScpcbaixa_GotFocus()
    If Opcao = "I" And (TxtScpcbaixa = "" Or Val(TxtScpcbaixa) = 0) Then
        TxtScpcbaixa = CStr(TblWorkEmp("Data"))
    End If
    TxtScpcbaixa.SelStart = 0
    TxtScpcbaixa.SelLength = Len(TxtScpcbaixa)
    TxtScpcbaixa.BackColor = &H80000016
End Sub
Private Sub TxtScpcbaixa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtScpcbaixa_KeyPress(KeyAscii As Integer)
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
Private Sub TxtScpcbaixa_LostFocus()
    TxtScpcbaixa.BackColor = &H80000005
    If Len(TxtScpcbaixa) <> 0 Then
        Set Foco = Me.TxtScpcbaixa
        MascTip = "##/##/####": MascCpo = TxtScpcbaixa: Mascara: TxtScpcbaixa = MascRet
    End If
End Sub
Private Sub TxtScpcbaixaok_DblClick()
    If Trim(TxtScpcbaixaok) = "" Then TxtScpcbaixaok = "X": SendKeys "{TAB}": Exit Sub
    If Trim(TxtScpcbaixaok) = "X" Then TxtScpcbaixaok = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtScpcbaixaok_GotFocus()
    TxtScpcbaixaok.SelStart = 0
    TxtScpcbaixaok.SelLength = Len(TxtScpcbaixaok)
    TxtScpcbaixaok.BackColor = &H80000016
End Sub
Private Sub TxtScpcbaixaok_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtScpcbaixaok_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtScpcbaixaok_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtScpcCidade_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtScpcCidade.SelStart = 0
    TxtScpcCidade.SelLength = Len(TxtScpcCidade)
    TxtScpcCidade.BackColor = &H80000016
End Sub
Private Sub TxtScpcCidade_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtScpcCidade = ""
        FocoPoint = True
        Set Foco = Me.TxtScpcCidade
        FrmGridCobSCPCCidade.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then Botao_Gravar
End Sub
Private Sub TxtScpcCidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtScpcCidade_LostFocus()
    TxtScpcCidade.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtScpcCidade) <> 0 Then
        MascTip = "##": MascCpo = TxtScpcCidade: Mascara: TxtScpcCidade = MascRet
        DescricaoScpcCidade
    End If
End Sub
Private Sub DescricaoScpcCidade()
    On Error Resume Next
    If TxtScpcCidade = "" Then Exit Sub
    SQL = "SELECT * FROM CobScpcCidade WHERE Codigo = " + AspTip + TxtScpcCidade + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDescricaoScpcCidade.Caption = TblCons("Nome")
    Else
        LblDescricaoScpcCidade.Caption = ""
        If TxtScpcCidade <> "" Then
            MsgBox "Scpc Cidade Não Cadastrada ...", vbExclamation, "Atenção !!!"
            TxtScpcCidade.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtObservacaoCobr_GotFocus()
    TxtObservacaoCobr.SelStart = 0
    TxtObservacaoCobr.SelLength = Len(TxtObservacaoCobr)
    TxtObservacaoCobr.BackColor = &H80000016
End Sub
Private Sub TxtObservacaoCobr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacaoCobr_KeyPress(KeyAscii As Integer)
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
Private Sub TxtObservacaoCobr_LostFocus()
    TxtObservacaoCobr.BackColor = &H80000005
End Sub
Private Sub TxtConsideracao_GotFocus()
    TxtConsideracao.SelStart = 0
    TxtConsideracao.SelLength = Len(TxtConsideracao)
    TxtConsideracao.BackColor = &H80000016
End Sub
Private Sub TxtConsideracao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtConsideracao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtConsideracao_LostFocus()
    TxtConsideracao.BackColor = &H80000005
End Sub
Private Sub TxtCobrador2_GotFocus()
    If Opcao = "I" Then
        SQL = "SELECT Max(CobDocCobr.Ficha) AS Ficha FROM CobDocCobr"
        Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCobDocCobr("Ficha")) Then
            TxtFicha = "000001"
        Else
            TxtFicha = CStr(Val(TblCobDocCobr("Ficha")) + 1)
        End If
        MascTip = "######": MascCpo = TxtFicha: Mascara: TxtFicha = MascRet
        '************************************************************************************************************************
        If CartaoResponsavel = "" Then CartaoResponsavel = TxtCartao
        '************************************************************************************************************************
        SQL = "SELECT Cep ,Bairro  FROM CadCliente WHERE Cartao = " + MSqlStr(TxtCartao)
        SQL = SQL + " AND INSTR(Nome,'INCLUIDO DIRETAMENTE PELO SISTEMA') = 0"
        Set TblConsCli = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCli.EOF) Then
            If TblConsCli("Cep") <> "00000000" Then
                SQL = "SELECT * FROM CobArea "
                SQL = SQL + " WHERE "
                SQL = SQL + " Cep = " + AspTip + TblConsCli("Cep") + AspTip
                Set TblConsArea = AbreTabela.SqlSELECT(SQL)
            Else
                Set TblConsCli = Nothing
                SQL = "SELECT Cep ,Bairro  FROM CadCliente WHERE Cartao = " + AspTip + CartaoResponsavel + AspTip
                SQL = SQL + " AND INSTR(Nome,'INCLUIDO DIRETAMENTE PELO SISTEMA') = 0"
                Set TblConsCli = AbreTabela.SqlSELECT(SQL)
            End If
        Else
            Set TblConsCli = Nothing
            SQL = "SELECT Cep ,Bairro  FROM CadCliente WHERE Cartao = " + AspTip + CartaoResponsavel + AspTip
            Set TblConsCli = AbreTabela.SqlSELECT(SQL)
        End If
        If TblConsCli("Cep") <> "00000000" Then
            SQL = "SELECT * FROM CobArea "
            SQL = SQL + " WHERE "
            SQL = SQL + " Cep = " + AspTip + TblConsCli("Cep") + AspTip
            Set TblConsArea = AbreTabela.SqlSELECT(SQL)
            If TblConsArea.EOF Then
                If Not (IsNull(TblConsCli("Bairro"))) Then
                    MsgBox UCase("Cobrador Não Cadastrado na Area") + Chr(13) + Chr(13) + "CEP:" + TblConsCli("Cep") + "-" + TblConsCli("Bairro"), vbExclamation, "Atenção !!!"
                Else
                    MsgBox UCase("Cobrador Não Cadastrado na Area") + Chr(13) + Chr(13) + "CEP:" + TblConsCli("Cep") + "  SEM BAIRRO  ", vbExclamation, "Atenção !!!"
                End If
            Else
                TxtCobrador2 = TblConsArea("Cobrador")
            End If
        Else
            TxtCobrador2 = "98"
        End If
        Set TblConsArea = Nothing
        Set TblConsCli = Nothing
    End If
    TxtCobrador2.SelStart = 0
    TxtCobrador2.SelLength = Len(TxtCobrador2)
    TxtCobrador2.BackColor = &H80000016
End Sub
Private Sub TxtCobrador2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCobrador2 = ""
        FocoPoint = True
        Set Foco = Me.TxtCobrador2
        FrmGridCobCobrador.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCobrador2_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCobrador2_LostFocus()
    TxtCobrador2.BackColor = &H80000005
    If TxtCobrador2 = "" Then Exit Sub
    If Len(TxtCobrador2) <> 0 Then
        MascTip = "##": MascCpo = TxtCobrador2: Mascara: TxtCobrador2 = MascRet
        SQL = "SELECT * FROM CobCobrador WHERE Codigo = " + AspTip + TxtCobrador2 + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If (TblCons.EOF) Then
            MsgBox "Cobrador Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCobrador2.SetFocus
            Set TblCons = Nothing
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAlinea2_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAlinea2.SelStart = 0
    TxtAlinea2.SelLength = Len(TxtAlinea2)
    TxtAlinea2.BackColor = &H80000016
End Sub
Private Sub TxtAlinea2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAlinea2 = ""
        FocoPoint = True
        Set Foco = FrmCobDocCobr.TxtAlinea2
        FrmGridCobAlinea.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAlinea2_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAlinea2_LostFocus()
    TxtAlinea2.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAlinea2) <> 0 Then
        MascTip = "##": MascCpo = TxtAlinea2: Mascara: TxtAlinea2 = MascRet
        DescricaoAlinea2
    End If
End Sub
Private Sub DescricaoAlinea2()
    On Error Resume Next
    SQL = "SELECT * FROM CobAlinea WHERE Codigo = " + AspTip + TxtAlinea2 + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAlinea2Descricao.Caption = TblCons("Nome")
    Else
        LblAlinea2Descricao.Caption = ""
        MsgBox "Alinea Não Cadastrada ...", vbExclamation, "Atenção !!!"
        TxtAlinea2.SetFocus
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCobradorrenegociado_GotFocus()
    TxtCobradorrenegociado.SelStart = 0
    TxtCobradorrenegociado.SelLength = Len(TxtCobradorrenegociado)
    TxtCobradorrenegociado.BackColor = &H80000016
End Sub
Private Sub TxtCobradorrenegociado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCobradorrenegociado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Opcao <> "I" Then
            SendKeys "{TAB}"
            Exit Sub
        Else
            TxtInclusao = CStr(TblWorkEmp("Data"))
            TxtRemetidocomissao = CStr(TblWorkEmp("Data"))
            Botao_Gravar
            Exit Sub
        End If
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCobradorrenegociado_LostFocus()
    TxtCobradorrenegociado.BackColor = &H80000005
    If TxtCobradorrenegociado = "" Then Exit Sub
    If Len(TxtCobradorrenegociado) <> 0 Then
        MascTip = "##": MascCpo = TxtCobradorrenegociado: Mascara: TxtCobradorrenegociado = MascRet
        SQL = "SELECT * FROM CobCobrador WHERE Codigo = " + AspTip + TxtCobradorrenegociado + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If (TblCons.EOF) Then
            MsgBox "Cobrador Não Cadastrado ...", vbExclamation, "Atenção !!!"
            TxtCobradorrenegociado.SetFocus
            Set TblCons = Nothing
        End If
    End If
End Sub
Private Sub ImprimeFicha()
    '   Screen.MousePointer = vbHourglass
    '    ImprimirLpt.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '   ImprimirLpt.ReportFileName = CaminhoRelatorio + "CobFicha.Rpt"
    '   ImprimirLpt.SELECTionFormula = "{CobDocCobr.Ficha} = " + asptip+ TxtFicha + Chr(34)
    '   ImprimirLpt.WindowTitle = "Emissão da Ficha de Cobrança"
    '   ImprimirLpt.Action = 1
    '   Screen.MousePointer = 0
End Sub
Private Sub CmdCmc7_Click()
    FraCmc7.Visible = True
    TxtLeitor.SetFocus
    TxtLeitor = ""
    OptCmc7 = True
End Sub
Private Sub TxtLeitor_GotFocus()
    TxtLeitor.SelStart = 0
    TxtLeitor.SelLength = Len(TxtLeitor)
    TxtLeitor.BackColor = &HC0&
End Sub
Private Sub TxtLeitor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLeitor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        ValidarLeitura
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub ValidarLeitura()
    SemConta = False
    If Len(TxtLeitor) <> 0 Then
        Ok = True
        TxtLeitor = UCase(TxtLeitor)
        If Not (Mid(TxtLeitor, 1, 1) <> "<" Or Mid(TxtLeitor, 1, 1) <> "*") Then Ok = False
        If Not (Mid(TxtLeitor, 10, 1) <> "<" Or Mid(TxtLeitor, 10, 1) <> "*") Then Ok = False
        If Not (Mid(TxtLeitor, 21, 1) <> ">" Or Mid(TxtLeitor, 21, 1) <> "*") Then Ok = False
        If Not (Right(TxtLeitor, 1) = "Ç" Or Right(TxtLeitor, 1) = ":" Or Right(TxtLeitor, 1) = "*") Then Ok = False
        If Ok = False Then
            MsgBox "Erro de Leitura !!!", vbCritical, "Atenção !!!"
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        Chave = Mid(TxtLeitor, 2, 7) + "0" + Mid(TxtLeitor, 26, 6) + "00"
        If Val(Chave) < 1999999999999# Then
            MsgBox "Erro de Leitura !!!", vbCritical, "Atenção !!!"
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        Especie = "CH"
        Banco = Mid(Chave, 1, 3)
        Agencia = "000" + Mid(Chave, 4, 4)
        Conta = "000" + Mid(Chave, 10, 5)
        Documento = "00" + Mid(TxtLeitor, 14, 6)
        LblNomeCobDoc = ""
        SQL = "SELECT Registro,Responsavel,Nome FROM CobDoc"
        SQL = SQL + " WHERE "
        SQL = SQL + " Banco =" + AspTip + Banco + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Agencia =" + AspTip + Agencia + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Documento =" + AspTip + Documento + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Conta LIKE " + AspTip + "%" + Trim(CStr(Val(Conta))) + "%" + AspTip
        SQL = SQL + " AND "
        SQL = SQL + " Especie =" + AspTip + Especie + AspTip
        Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
        If TblCobDoc.EOF Then
            Msg = MsgBox("NÃO Cadastrado ..." + Chr(13) + "Analisar sem a conta ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
            If Msg = vbYes Then
                SemConta = True
                Set TblCobDoc = Nothing
                SQL = "SELECT Registro,Responsavel,Nome FROM CobDoc"
                SQL = SQL + " WHERE "
                SQL = SQL + " Banco =" + AspTip + Banco + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Agencia =" + AspTip + Agencia + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Documento =" + AspTip + Documento + AspTip
                SQL = SQL + " AND "
                SQL = SQL + " Especie =" + AspTip + Especie + AspTip
                Set TblCobDoc = AbreTabela.SqlSELECT(SQL)
                If TblCobDoc.EOF Then
                    MsgBox "NÃO Cadastrado ...", vbExclamation, "Atenção !!!"
                    TxtLeitor = ""
                    TxtLeitor.SetFocus
                    Exit Sub
                Else
                    TxtRegistroCobr = TblCobDoc("Registro")
                    CartaoResponsavel = TblCobDoc("Responsavel")
                    NomeCobDoc = TblCobDoc("Nome")
                    FraCmc7.Visible = False
                    DoEvents
                    SQL = "SELECT Registro,Responsavel FROM CobDoc WHERE Registro = " + AspTip + TxtRegistroCobr + AspTip
                    Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
                    Ler_Tabela
                    If MVal(TxtAlinea2) = 0 Then TxtAlinea2 = "12"
                    TxtCobrador2.SetFocus
                    TxtCobrador2.SelStart = 0
                    TxtCobrador2.SelLength = Len(TxtRegistroCobr)
                    TxtCobrador2.BackColor = &H80000016
                    LblNomeCobDoc = NomeCobDoc
                    DoEvents
                    Exit Sub
                End If
                TxtLeitor = ""
                TxtLeitor.SetFocus
                Exit Sub
            End If
        End If
        TxtRegistroCobr = TblCobDoc("Registro")
        CartaoResponsavel = TblCobDoc("Responsavel")
        NomeCobDoc = TblCobDoc("Nome")
        FraCmc7.Visible = False
        DoEvents
        SQL = "SELECT Registro FROM CobDoc WHERE Registro = " + AspTip + TxtRegistroCobr + AspTip
        Set TblCobDocCobr = AbreTabela.SqlSELECT(SQL)
        Ler_Tabela
        If MVal(TxtAlinea2) = 0 Then TxtAlinea2 = "12"
        TxtCobrador2.SetFocus
        TxtCobrador2.SelStart = 0
        TxtCobrador2.SelLength = Len(TxtRegistroCobr)
        TxtCobrador2.BackColor = &H80000016
        LblNomeCobDoc = NomeCobDoc
        DoEvents
        ClienteDireto
        SQL = "SELECT Registro FROM CobDocCobr WHERE Registro = " + AspTip + TxtRegistroCobr + AspTip
        Set TblConsCobr = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCobr.EOF) Then
            MsgBox "Documento Já Cadastrado no Sistema de Cobrança !!!", vbCritical, "Atenção !!!"
            FraCmc7.Visible = True
            TxtLeitor = ""
            TxtLeitor.SetFocus
            Exit Sub
        End If
        Exit Sub
    End If
End Sub
Private Sub CmdCmc7Cancel_Click()
    TxtRegistroCobr = ""
    FraCmc7.Visible = False
    Limpa_Campos
    Ativa_Botao
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
