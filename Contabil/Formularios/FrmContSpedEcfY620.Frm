VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContSpedEcfY672 
   Caption         =   "Cadastro de  Outras InFormações (Lucro Presumido) (Y672)"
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
   Icon            =   "FrmContSpedEcfY620.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   30
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1500
         MaxLength       =   10
         TabIndex        =   2
         Top             =   400
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3700
         MaxLength       =   2
         TabIndex        =   4
         Top             =   400
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10050
         MaxLength       =   10
         TabIndex        =   7
         Top             =   400
         Width           =   1200
      End
      Begin VB.TextBox TxtVl_CapItal_Ant 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   9
         ToolTipText     =   "02-Capital Registrado do Ano Anterior"
         Top             =   720
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_CapItal 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5100
         MaxLength       =   16
         TabIndex        =   11
         ToolTipText     =   "03-Capital Registrado"
         Top             =   720
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Estoque_Ant 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1515
         MaxLength       =   16
         TabIndex        =   13
         ToolTipText     =   "04-Estoques do Ano Anterior"
         Top             =   1050
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Estoques 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5070
         MaxLength       =   16
         TabIndex        =   15
         ToolTipText     =   "05-Estoques"
         Top             =   1065
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Caixa_Ant 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   17
         ToolTipText     =   "06-Saldo de Caixa e Bancos do Ano Anterior"
         Top             =   1365
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Caixa 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5055
         MaxLength       =   16
         TabIndex        =   19
         ToolTipText     =   "07-Saldo de Caixa e Bancos"
         Top             =   1395
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Aplic_Fin_Ant 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1530
         MaxLength       =   16
         TabIndex        =   21
         ToolTipText     =   "08-Saldo de Aplicações Financeiras do Ano Anterior"
         Top             =   1695
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Aplic_Fin 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5100
         MaxLength       =   16
         TabIndex        =   23
         ToolTipText     =   "09-Saldo de Aplicações Financeiras"
         Top             =   1725
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Cta_Rec_Ant 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1515
         MaxLength       =   16
         TabIndex        =   25
         ToolTipText     =   "10-Contas a Receber do Ano Anterior"
         Top             =   2025
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Cta_Rec 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5220
         MaxLength       =   16
         TabIndex        =   27
         ToolTipText     =   "11-Contas a Receber"
         Top             =   2040
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Cta_Pag_Ant 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1590
         MaxLength       =   16
         TabIndex        =   29
         ToolTipText     =   "12-Contas a Pagar do Ano Anterior"
         Top             =   2370
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Cta_Pag 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5085
         MaxLength       =   16
         TabIndex        =   31
         ToolTipText     =   "13-Contas a Pagar"
         Top             =   2370
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Compra_Merc 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   33
         ToolTipText     =   "14-Compras de Mercadorias no Ano-Calendário"
         Top             =   2715
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Compra_Ativo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5100
         MaxLength       =   16
         TabIndex        =   35
         ToolTipText     =   "15-Compras de Elementos do Ativo no Ano-Calendário"
         Top             =   2715
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Receitas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1215
         MaxLength       =   16
         TabIndex        =   37
         ToolTipText     =   "6-Receitas e Rendimentos Não Tributáveis"
         Top             =   2985
         Width           =   1920
      End
      Begin VB.TextBox TxtTot_Ativo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5070
         MaxLength       =   16
         TabIndex        =   39
         ToolTipText     =   "Total do Ativo: Valor total do Ativo no fim do Ano "
         Top             =   3045
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Folha 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1410
         MaxLength       =   16
         TabIndex        =   41
         ToolTipText     =   "Valor Total da Folha Sujeita à Alíquota Reduzida"
         Top             =   3285
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Aliq_Red 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5295
         MaxLength       =   9
         TabIndex        =   43
         ToolTipText     =   "Alíquota Reduzida"
         Top             =   3375
         Width           =   1080
      End
      Begin VB.TextBox TxtInd_Reg_Apur 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1830
         MaxLength       =   1
         TabIndex        =   45
         ToolTipText     =   "Regime de Apuração das Receitas - 1 Caixa 2-Competencia"
         Top             =   3780
         Width           =   250
      End
      Begin VB.TextBox TxtInd_Aval_EstOq 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5430
         MaxLength       =   1
         TabIndex        =   47
         ToolTipText     =   "21-Método de Avaliação de Estoques"
         Top             =   3780
         Width           =   250
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   48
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
         TabIndex        =   49
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY620.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   50
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY620.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   51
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
         TabIndex        =   52
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY620.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   53
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY620.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   54
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContSpedEcfY620.frx":2612
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   55
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   56
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   90
         Top             =   5550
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
         Left            =   10890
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
               Picture         =   "FrmContSpedEcfY620.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY620.frx":4CBC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   58
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContSpedEcfY620.frx":4FD6
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   400
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   2970
         TabIndex        =   3
         Top             =   400
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4170
         TabIndex        =   5
         Top             =   400
         Width           =   4875
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   9480
         TabIndex        =   6
         Top             =   400
         Width           =   420
      End
      Begin VB.Label LblVl_CapItal_Ant 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_CapItal_Ant :"
         Height          =   210
         Left            =   150
         TabIndex        =   8
         Top             =   720
         Width           =   1155
      End
      Begin VB.Label LblVl_CapItal 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_CapItal :"
         Height          =   210
         Left            =   3700
         TabIndex        =   10
         Top             =   720
         Width           =   810
      End
      Begin VB.Label LblVl_Estoque_Ant 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Estoque_Ant :"
         Height          =   210
         Left            =   105
         TabIndex        =   12
         Top             =   1050
         Width           =   1260
      End
      Begin VB.Label LblVl_Estoques 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Estoques :"
         Height          =   210
         Left            =   3690
         TabIndex        =   14
         Top             =   1095
         Width           =   1005
      End
      Begin VB.Label LblVl_Caixa_Ant 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Caixa_Ant :"
         Height          =   210
         Left            =   105
         TabIndex        =   16
         Top             =   1365
         Width           =   1080
      End
      Begin VB.Label LblVl_Caixa 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Caixa :"
         Height          =   210
         Left            =   3645
         TabIndex        =   18
         Top             =   1395
         Width           =   735
      End
      Begin VB.Label LblVl_Aplic_Fin_Ant 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Aplic_Fin_Ant :"
         Height          =   210
         Left            =   150
         TabIndex        =   20
         Top             =   1725
         Width           =   1335
      End
      Begin VB.Label LblVl_Aplic_Fin 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Aplic_Fin :"
         Height          =   210
         Left            =   3705
         TabIndex        =   22
         Top             =   1725
         Width           =   990
      End
      Begin VB.Label LblVl_Cta_Rec_Ant 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Cta_Rec_Ant :"
         Height          =   210
         Left            =   105
         TabIndex        =   24
         Top             =   2025
         Width           =   1290
      End
      Begin VB.Label LblVl_Cta_Rec 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Cta_Rec :"
         Height          =   210
         Left            =   3870
         TabIndex        =   26
         Top             =   2040
         Width           =   945
      End
      Begin VB.Label LblVl_Cta_Pag_Ant 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Cta_Pag_Ant :"
         Height          =   210
         Left            =   195
         TabIndex        =   28
         Top             =   2370
         Width           =   1275
      End
      Begin VB.Label LblVl_Cta_Pag 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Cta_Pag :"
         Height          =   210
         Left            =   3675
         TabIndex        =   30
         Top             =   2370
         Width           =   930
      End
      Begin VB.Label LblVl_Compra_Merc 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Compra_Merc :"
         Height          =   210
         Left            =   150
         TabIndex        =   32
         Top             =   2715
         Width           =   1335
      End
      Begin VB.Label LblVl_Compra_Ativo 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Compra_Ativo :"
         Height          =   210
         Left            =   3705
         TabIndex        =   34
         Top             =   2715
         Width           =   1350
      End
      Begin VB.Label LblVl_Receitas 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Receitas :"
         Height          =   210
         Left            =   -195
         TabIndex        =   36
         Top             =   2985
         Width           =   960
      End
      Begin VB.Label LblTot_Ativo 
         AutoSize        =   -1  'True
         Caption         =   "&Tot_Ativo :"
         Height          =   210
         Left            =   3720
         TabIndex        =   38
         Top             =   3045
         Width           =   780
      End
      Begin VB.Label LblVl_Folha 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Folha :"
         Height          =   210
         Left            =   15
         TabIndex        =   40
         Top             =   3285
         Width           =   720
      End
      Begin VB.Label LblVl_Aliq_Red 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Aliq_Red :"
         Height          =   210
         Left            =   3885
         TabIndex        =   42
         Top             =   3375
         Width           =   975
      End
      Begin VB.Label LblInd_Reg_Apur 
         AutoSize        =   -1  'True
         Caption         =   "&Ind_Reg_Apur :"
         Height          =   210
         Left            =   480
         TabIndex        =   44
         Top             =   3780
         Width           =   1125
      End
      Begin VB.Label LblInd_Aval_EstOq 
         AutoSize        =   -1  'True
         Caption         =   "&Ind_Aval_EstOq :"
         Height          =   210
         Left            =   4035
         TabIndex        =   46
         Top             =   3780
         Width           =   1245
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
         TabIndex        =   59
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   57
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
Attribute VB_Name = "FrmContSpedEcfY672"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblContSpedEcfY620 As Recordset
Dim TblContSpedEcfY620Aux As Recordset
Dim Registro As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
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
    TabNavegacao.Enabled = False
    '****************************************************************************************************************************
    '                    HELP
    '****************************************************************************************************************************
    Arq = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Pdf"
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
    OptRegistro.Visible = False
    OptEmpresa.Visible = False
    OptRegistro.Value = False
    OptEmpresa.Value = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TabNavegacao.Enabled = True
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
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtVl_CapItal_Ant.Enabled = True
    TxtVl_CapItal.Enabled = True
    TxtVl_Estoque_Ant.Enabled = True
    TxtVl_Estoques.Enabled = True
    TxtVl_Caixa_Ant.Enabled = True
    TxtVl_Caixa.Enabled = True
    TxtVl_Aplic_Fin_Ant.Enabled = True
    TxtVl_Aplic_Fin.Enabled = True
    TxtVl_Cta_Rec_Ant.Enabled = True
    TxtVl_Cta_Rec.Enabled = True
    TxtVl_Cta_Pag_Ant.Enabled = True
    TxtVl_Cta_Pag.Enabled = True
    TxtVl_Compra_Merc.Enabled = True
    TxtVl_Compra_Ativo.Enabled = True
    TxtVl_Receitas.Enabled = True
    TxtTot_Ativo.Enabled = True
    TxtVl_Folha.Enabled = True
    TxtVl_Aliq_Red.Enabled = True
    TxtInd_Reg_Apur.Enabled = True
    TxtInd_Aval_EstOq.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtVl_CapItal_Ant.Enabled = False
    TxtVl_CapItal.Enabled = False
    TxtVl_Estoque_Ant.Enabled = False
    TxtVl_Estoques.Enabled = False
    TxtVl_Caixa_Ant.Enabled = False
    TxtVl_Caixa.Enabled = False
    TxtVl_Aplic_Fin_Ant.Enabled = False
    TxtVl_Aplic_Fin.Enabled = False
    TxtVl_Cta_Rec_Ant.Enabled = False
    TxtVl_Cta_Rec.Enabled = False
    TxtVl_Cta_Pag_Ant.Enabled = False
    TxtVl_Cta_Pag.Enabled = False
    TxtVl_Compra_Merc.Enabled = False
    TxtVl_Compra_Ativo.Enabled = False
    TxtVl_Receitas.Enabled = False
    TxtTot_Ativo.Enabled = False
    TxtVl_Folha.Enabled = False
    TxtVl_Aliq_Red.Enabled = False
    TxtInd_Reg_Apur.Enabled = False
    TxtInd_Aval_EstOq.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContSpedEcfY620.EOF Or TblContSpedEcfY620.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContSpedEcfY620 WHERE Registro = " + MSqlStr(TblContSpedEcfY620("Registro"))
    Set TblContSpedEcfY620Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContSpedEcfY620Aux("Registro"))) Then TxtRegistro = Trim(TblContSpedEcfY620Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblContSpedEcfY620Aux("Empresa"))) Then TxtEmpresa = Trim(TblContSpedEcfY620Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContSpedEcfY620Aux("Data"))) Then TxtData = Trim(TblContSpedEcfY620Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_CapItal_Ant"))) Then TxtVl_CapItal_Ant = MFormat(TblContSpedEcfY620Aux("Vl_CapItal_Ant"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_CapItal"))) Then TxtVl_CapItal = MFormat(TblContSpedEcfY620Aux("Vl_CapItal"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Estoque_Ant"))) Then TxtVl_Estoque_Ant = MFormat(TblContSpedEcfY620Aux("Vl_Estoque_Ant"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Estoques"))) Then TxtVl_Estoques = MFormat(TblContSpedEcfY620Aux("Vl_Estoques"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Caixa_Ant"))) Then TxtVl_Caixa_Ant = MFormat(TblContSpedEcfY620Aux("Vl_Caixa_Ant"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Caixa"))) Then TxtVl_Caixa = MFormat(TblContSpedEcfY620Aux("Vl_Caixa"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Aplic_Fin_Ant"))) Then TxtVl_Aplic_Fin_Ant = MFormat(TblContSpedEcfY620Aux("Vl_Aplic_Fin_Ant"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Aplic_Fin"))) Then TxtVl_Aplic_Fin = MFormat(TblContSpedEcfY620Aux("Vl_Aplic_Fin"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Cta_Rec_Ant"))) Then TxtVl_Cta_Rec_Ant = MFormat(TblContSpedEcfY620Aux("Vl_Cta_Rec_Ant"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Cta_Rec"))) Then TxtVl_Cta_Rec = MFormat(TblContSpedEcfY620Aux("Vl_Cta_Rec"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Cta_Pag_Ant"))) Then TxtVl_Cta_Pag_Ant = MFormat(TblContSpedEcfY620Aux("Vl_Cta_Pag_Ant"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Cta_Pag"))) Then TxtVl_Cta_Pag = MFormat(TblContSpedEcfY620Aux("Vl_Cta_Pag"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Compra_Merc"))) Then TxtVl_Compra_Merc = MFormat(TblContSpedEcfY620Aux("Vl_Compra_Merc"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Compra_Ativo"))) Then TxtVl_Compra_Ativo = MFormat(TblContSpedEcfY620Aux("Vl_Compra_Ativo"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Receitas"))) Then TxtVl_Receitas = MFormat(TblContSpedEcfY620Aux("Vl_Receitas"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Tot_Ativo"))) Then TxtTot_Ativo = MFormat(TblContSpedEcfY620Aux("Tot_Ativo"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Folha"))) Then TxtVl_Folha = MFormat(TblContSpedEcfY620Aux("Vl_Folha"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY620Aux("Vl_Aliq_Red"))) Then TxtVl_Aliq_Red = MFormat(TblContSpedEcfY620Aux("Vl_Aliq_Red"), "999#,####")
    If Not (IsNull(TblContSpedEcfY620Aux("Ind_Reg_Apur"))) Then TxtInd_Reg_Apur = Trim(TblContSpedEcfY620Aux("Ind_Reg_Apur")) Else TxtInd_Reg_Apur = ""
    If Not (IsNull(TblContSpedEcfY620Aux("Ind_Aval_EstOq"))) Then TxtInd_Aval_EstOq = Trim(TblContSpedEcfY620Aux("Ind_Aval_EstOq")) Else TxtInd_Aval_EstOq = ""
    DescricaoEmpresa
    Registro = TxtRegistro
    DispLblNavegacao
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
    ' If Opcao = "I" Or Opcao = "A" Then
    '    Gravar_Tabela
    ' End If
    'If Opcao = "I" Then
    '    Opcao = "A"
    '    Gravar.Caption = "&Alterar"
    'End If
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_CapItal_Ant": CpoTxt(NCpo) = TxtVl_CapItal_Ant: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_CapItal": CpoTxt(NCpo) = TxtVl_CapItal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Estoque_Ant": CpoTxt(NCpo) = TxtVl_Estoque_Ant: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Estoques": CpoTxt(NCpo) = TxtVl_Estoques: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Caixa_Ant": CpoTxt(NCpo) = TxtVl_Caixa_Ant: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Caixa": CpoTxt(NCpo) = TxtVl_Caixa: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Aplic_Fin_Ant": CpoTxt(NCpo) = TxtVl_Aplic_Fin_Ant: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Aplic_Fin": CpoTxt(NCpo) = TxtVl_Aplic_Fin: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Cta_Rec_Ant": CpoTxt(NCpo) = TxtVl_Cta_Rec_Ant: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Cta_Rec": CpoTxt(NCpo) = TxtVl_Cta_Rec: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Cta_Pag_Ant": CpoTxt(NCpo) = TxtVl_Cta_Pag_Ant: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Cta_Pag": CpoTxt(NCpo) = TxtVl_Cta_Pag: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Compra_Merc": CpoTxt(NCpo) = TxtVl_Compra_Merc: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Compra_Ativo": CpoTxt(NCpo) = TxtVl_Compra_Ativo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Receitas": CpoTxt(NCpo) = TxtVl_Receitas: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tot_Ativo": CpoTxt(NCpo) = TxtTot_Ativo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Folha": CpoTxt(NCpo) = TxtVl_Folha: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Aliq_Red": CpoTxt(NCpo) = TxtVl_Aliq_Red: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ind_Reg_Apur": CpoTxt(NCpo) = TxtInd_Reg_Apur: CpoMas(NCpo) = "A1AHK"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ind_Aval_EstOq": CpoTxt(NCpo) = TxtInd_Aval_EstOq: CpoMas(NCpo) = "A1AHK"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM ContSpedEcfY620 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO ContSpedEcfY620(" + Chr(13)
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
                    SQL = SQL + MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    SQL = SQL + MSqlStr(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    SQL = SQL + MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContSpedEcfY620 SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    CpoDad = MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoDad = MSqlStr(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    CpoDad = MSqlDat(MFormatDH(CpoTxt(A), CpoMas(A), False))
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
    TabNavegacao.Tab = 0
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtVl_CapItal_Ant = ""
    TxtVl_CapItal = ""
    TxtVl_Estoque_Ant = ""
    TxtVl_Estoques = ""
    TxtVl_Caixa_Ant = ""
    TxtVl_Caixa = ""
    TxtVl_Aplic_Fin_Ant = ""
    TxtVl_Aplic_Fin = ""
    TxtVl_Cta_Rec_Ant = ""
    TxtVl_Cta_Rec = ""
    TxtVl_Cta_Pag_Ant = ""
    TxtVl_Cta_Pag = ""
    TxtVl_Compra_Merc = ""
    TxtVl_Compra_Ativo = ""
    TxtVl_Receitas = ""
    TxtTot_Ativo = ""
    TxtVl_Folha = ""
    TxtVl_Aliq_Red = ""
    TxtInd_Reg_Apur = ""
    TxtInd_Aval_EstOq = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + MSqlStr(UCase("ContSpedEcfY620")) + Chr(13)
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
                        If Controle = "" Then TabNavegacao.Tab = Controle.Tag: Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                    End If
                End If
                Next
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
        'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtData  = "" Then TxtData.SetFocus : Exit Sub
        'If TxtVl_CapItal_Ant  = "" Then TxtVl_CapItal_Ant.SetFocus : Exit Sub
        'If TxtVl_CapItal  = "" Then TxtVl_CapItal.SetFocus : Exit Sub
        'If TxtVl_Estoque_Ant  = "" Then TxtVl_Estoque_Ant.SetFocus : Exit Sub
        'If TxtVl_Estoques  = "" Then TxtVl_Estoques.SetFocus : Exit Sub
        'If TxtVl_Caixa_Ant  = "" Then TxtVl_Caixa_Ant.SetFocus : Exit Sub
        'If TxtVl_Caixa  = "" Then TxtVl_Caixa.SetFocus : Exit Sub
        'If TxtVl_Aplic_Fin_Ant  = "" Then TxtVl_Aplic_Fin_Ant.SetFocus : Exit Sub
        'If TxtVl_Aplic_Fin  = "" Then TxtVl_Aplic_Fin.SetFocus : Exit Sub
        'If TxtVl_Cta_Rec_Ant  = "" Then TxtVl_Cta_Rec_Ant.SetFocus : Exit Sub
        'If TxtVl_Cta_Rec  = "" Then TxtVl_Cta_Rec.SetFocus : Exit Sub
        'If TxtVl_Cta_Pag_Ant  = "" Then TxtVl_Cta_Pag_Ant.SetFocus : Exit Sub
        'If TxtVl_Cta_Pag  = "" Then TxtVl_Cta_Pag.SetFocus : Exit Sub
        'If TxtVl_Compra_Merc  = "" Then TxtVl_Compra_Merc.SetFocus : Exit Sub
        'If TxtVl_Compra_Ativo  = "" Then TxtVl_Compra_Ativo.SetFocus : Exit Sub
        'If TxtVl_Receitas  = "" Then TxtVl_Receitas.SetFocus : Exit Sub
        'If TxtTot_Ativo  = "" Then TxtTot_Ativo.SetFocus : Exit Sub
        'If TxtVl_Folha  = "" Then TxtVl_Folha.SetFocus : Exit Sub
        'If TxtVl_Aliq_Red  = "" Then TxtVl_Aliq_Red.SetFocus : Exit Sub
        'If TxtInd_Reg_Apur  = "" Then TxtInd_Reg_Apur.SetFocus : Exit Sub
        'If TxtInd_Aval_EstOq  = "" Then TxtInd_Aval_EstOq.SetFocus : Exit Sub
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    '****************************************************************************************************************************
    CmdOkEfetivar.Visible = False
    '****************************************************************************************************************************
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
        Exit Sub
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
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContSpedEcfY620.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContSpedEcfY620"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContSpedEcfY620.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
        Exit Sub
    End If
    If Button.Key = "CmdSobre" Then
        HelpPdf = "F:\Integrado\Help\" + Mid(Me.Name, 4) + ".Pdf"
        ViewPdf (HelpPdf)
        Exit Sub
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM ContSpedEcfY620 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblContSpedEcfY620 = AbreTabela.SqlSELECT(SQL)
            If Not (TblContSpedEcfY620.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtRegistro.SetFocus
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
    'OptRegistro_Click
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
    TblContSpedEcfY620.MoveFirst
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
    If TblContSpedEcfY620.BOF Then Exit Sub
    TblContSpedEcfY620.MovePrevious
    If TblContSpedEcfY620.BOF Then Exit Sub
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
    If TblContSpedEcfY620.EOF Then Exit Sub
    TblContSpedEcfY620.MoveNext
    If TblContSpedEcfY620.EOF Then Exit Sub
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
    TblContSpedEcfY620.MoveLast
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
    Navega.SelStart = TblContSpedEcfY620.AbsolutePosition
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
    TblContSpedEcfY620.MoveFirst
    TblContSpedEcfY620.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContSpedEcfY620"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContSpedEcfY620"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblContSpedEcfY620 = AbreTabela.SqlSELECT(SQL)
    TblContSpedEcfY620.MoveFirst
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
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContSpedEcfY620"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContSpedEcfY620"
    SQ = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblContSpedEcfY620 = AbreTabela.SqlSELECT(SQL)
    TblContSpedEcfY620.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRegistro_DblClick()
    If Opcao = "E" Or Opcao = "A" Or Opcao = "V" Then
        SQL = " SELECT MAX(Registro)" + Chr(13)
        SQL = SQL + "  FROM ContSpedEcfY620" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtRegistro = MNull(TblCons(0))
        End If
        Set TblCons = Nothing
        TxtRegistro.SelStart = 0
        TxtRegistro.SelLength = Len(TxtRegistro)
        TxtRegistro.BackColor = &H80000016
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        If TxtRegistro = "" Then
            TxtRegistro = MFormat(MVal(PSqlMaxReg("ContSpedEcfY620", "Registro", TblWorkEmp("Empresa")) + 1), "##########")
            'TxtRegistro = PSqlRegSeq("ContSpedEcfY620",TblWorkEmp("Empresa"), True)
            'TxtRegistro = PSqlCodDisp("ContSpedEcfY620",10,TblWorkEmp("Empresa"))
            'TxtRegistro = PSqlCodDispPadrao("ContSpedEcfY620",10,TblWorkEmp("Empresa"))
            TxtRegistro.Locked = True
        End If
    Else
        TxtRegistro.Locked = False
    End If
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtRegistro
        FrmGridContSpedEcfY620.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtRegistro = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        '   DescricaoRegistro
        '   DESREMARK QUANDO HOUVER GRID
        '   If Opcao = "A" Then
        '      CmdXXXXX(0).SetFocus '
        '      Exit Sub
        '   Else
        SendKeys "{TAB}"
        Exit Sub
        '   End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistro_LostFocus()
    TxtRegistro.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "##########"), 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DispLblNavegacao
    SQL = "SELECT Registro FROM ContSpedEcfY620 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblContSpedEcfY620 = AbreTabela.SqlSELECT(SQL)
    If Not (TblContSpedEcfY620.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção"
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
        FGrid = True
        Set Foco = Me.TxtEmpresa
        FrmGridEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        TxtEmpresa = MFormat(TxtEmpresa, "##")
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
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção"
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        TxtData = MFormat(TxtData, "##/##/####")
    End If
End Sub
Private Sub TxtVl_CapItal_Ant_GotFocus()
    TxtVl_CapItal_Ant.SelStart = 0
    TxtVl_CapItal_Ant.SelLength = Len(TxtVl_CapItal_Ant)
    TxtVl_CapItal_Ant.BackColor = &H80000016
End Sub
Private Sub TxtVl_CapItal_Ant_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_CapItal_Ant_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_CapItal_Ant_LostFocus()
    TxtVl_CapItal_Ant.BackColor = &H80000005
    If Len(TxtVl_CapItal_Ant) <> 0 Then
        TxtVl_CapItal_Ant = MFormat(TxtVl_CapItal_Ant, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_CapItal_GotFocus()
    TxtVl_CapItal.SelStart = 0
    TxtVl_CapItal.SelLength = Len(TxtVl_CapItal)
    TxtVl_CapItal.BackColor = &H80000016
End Sub
Private Sub TxtVl_CapItal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_CapItal_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_CapItal_LostFocus()
    TxtVl_CapItal.BackColor = &H80000005
    If Len(TxtVl_CapItal) <> 0 Then
        TxtVl_CapItal = MFormat(TxtVl_CapItal, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Estoque_Ant_GotFocus()
    TxtVl_Estoque_Ant.SelStart = 0
    TxtVl_Estoque_Ant.SelLength = Len(TxtVl_Estoque_Ant)
    TxtVl_Estoque_Ant.BackColor = &H80000016
End Sub
Private Sub TxtVl_Estoque_Ant_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Estoque_Ant_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Estoque_Ant_LostFocus()
    TxtVl_Estoque_Ant.BackColor = &H80000005
    If Len(TxtVl_Estoque_Ant) <> 0 Then
        TxtVl_Estoque_Ant = MFormat(TxtVl_Estoque_Ant, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Estoques_GotFocus()
    TxtVl_Estoques.SelStart = 0
    TxtVl_Estoques.SelLength = Len(TxtVl_Estoques)
    TxtVl_Estoques.BackColor = &H80000016
End Sub
Private Sub TxtVl_Estoques_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Estoques_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Estoques_LostFocus()
    TxtVl_Estoques.BackColor = &H80000005
    If Len(TxtVl_Estoques) <> 0 Then
        TxtVl_Estoques = MFormat(TxtVl_Estoques, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Caixa_Ant_GotFocus()
    TxtVl_Caixa_Ant.SelStart = 0
    TxtVl_Caixa_Ant.SelLength = Len(TxtVl_Caixa_Ant)
    TxtVl_Caixa_Ant.BackColor = &H80000016
End Sub
Private Sub TxtVl_Caixa_Ant_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Caixa_Ant_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Caixa_Ant_LostFocus()
    TxtVl_Caixa_Ant.BackColor = &H80000005
    If Len(TxtVl_Caixa_Ant) <> 0 Then
        TxtVl_Caixa_Ant = MFormat(TxtVl_Caixa_Ant, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Caixa_GotFocus()
    TxtVl_Caixa.SelStart = 0
    TxtVl_Caixa.SelLength = Len(TxtVl_Caixa)
    TxtVl_Caixa.BackColor = &H80000016
End Sub
Private Sub TxtVl_Caixa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Caixa_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Caixa_LostFocus()
    TxtVl_Caixa.BackColor = &H80000005
    If Len(TxtVl_Caixa) <> 0 Then
        TxtVl_Caixa = MFormat(TxtVl_Caixa, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Aplic_Fin_Ant_GotFocus()
    TxtVl_Aplic_Fin_Ant.SelStart = 0
    TxtVl_Aplic_Fin_Ant.SelLength = Len(TxtVl_Aplic_Fin_Ant)
    TxtVl_Aplic_Fin_Ant.BackColor = &H80000016
End Sub
Private Sub TxtVl_Aplic_Fin_Ant_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Aplic_Fin_Ant_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Aplic_Fin_Ant_LostFocus()
    TxtVl_Aplic_Fin_Ant.BackColor = &H80000005
    If Len(TxtVl_Aplic_Fin_Ant) <> 0 Then
        TxtVl_Aplic_Fin_Ant = MFormat(TxtVl_Aplic_Fin_Ant, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Aplic_Fin_GotFocus()
    TxtVl_Aplic_Fin.SelStart = 0
    TxtVl_Aplic_Fin.SelLength = Len(TxtVl_Aplic_Fin)
    TxtVl_Aplic_Fin.BackColor = &H80000016
End Sub
Private Sub TxtVl_Aplic_Fin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Aplic_Fin_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Aplic_Fin_LostFocus()
    TxtVl_Aplic_Fin.BackColor = &H80000005
    If Len(TxtVl_Aplic_Fin) <> 0 Then
        TxtVl_Aplic_Fin = MFormat(TxtVl_Aplic_Fin, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Cta_Rec_Ant_GotFocus()
    TxtVl_Cta_Rec_Ant.SelStart = 0
    TxtVl_Cta_Rec_Ant.SelLength = Len(TxtVl_Cta_Rec_Ant)
    TxtVl_Cta_Rec_Ant.BackColor = &H80000016
End Sub
Private Sub TxtVl_Cta_Rec_Ant_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Cta_Rec_Ant_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Cta_Rec_Ant_LostFocus()
    TxtVl_Cta_Rec_Ant.BackColor = &H80000005
    If Len(TxtVl_Cta_Rec_Ant) <> 0 Then
        TxtVl_Cta_Rec_Ant = MFormat(TxtVl_Cta_Rec_Ant, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Cta_Rec_GotFocus()
    TxtVl_Cta_Rec.SelStart = 0
    TxtVl_Cta_Rec.SelLength = Len(TxtVl_Cta_Rec)
    TxtVl_Cta_Rec.BackColor = &H80000016
End Sub
Private Sub TxtVl_Cta_Rec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Cta_Rec_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Cta_Rec_LostFocus()
    TxtVl_Cta_Rec.BackColor = &H80000005
    If Len(TxtVl_Cta_Rec) <> 0 Then
        TxtVl_Cta_Rec = MFormat(TxtVl_Cta_Rec, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Cta_Pag_Ant_GotFocus()
    TxtVl_Cta_Pag_Ant.SelStart = 0
    TxtVl_Cta_Pag_Ant.SelLength = Len(TxtVl_Cta_Pag_Ant)
    TxtVl_Cta_Pag_Ant.BackColor = &H80000016
End Sub
Private Sub TxtVl_Cta_Pag_Ant_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Cta_Pag_Ant_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Cta_Pag_Ant_LostFocus()
    TxtVl_Cta_Pag_Ant.BackColor = &H80000005
    If Len(TxtVl_Cta_Pag_Ant) <> 0 Then
        TxtVl_Cta_Pag_Ant = MFormat(TxtVl_Cta_Pag_Ant, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Cta_Pag_GotFocus()
    TxtVl_Cta_Pag.SelStart = 0
    TxtVl_Cta_Pag.SelLength = Len(TxtVl_Cta_Pag)
    TxtVl_Cta_Pag.BackColor = &H80000016
End Sub
Private Sub TxtVl_Cta_Pag_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Cta_Pag_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Cta_Pag_LostFocus()
    TxtVl_Cta_Pag.BackColor = &H80000005
    If Len(TxtVl_Cta_Pag) <> 0 Then
        TxtVl_Cta_Pag = MFormat(TxtVl_Cta_Pag, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Compra_Merc_GotFocus()
    TxtVl_Compra_Merc.SelStart = 0
    TxtVl_Compra_Merc.SelLength = Len(TxtVl_Compra_Merc)
    TxtVl_Compra_Merc.BackColor = &H80000016
End Sub
Private Sub TxtVl_Compra_Merc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Compra_Merc_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Compra_Merc_LostFocus()
    TxtVl_Compra_Merc.BackColor = &H80000005
    If Len(TxtVl_Compra_Merc) <> 0 Then
        TxtVl_Compra_Merc = MFormat(TxtVl_Compra_Merc, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Compra_Ativo_GotFocus()
    TxtVl_Compra_Ativo.SelStart = 0
    TxtVl_Compra_Ativo.SelLength = Len(TxtVl_Compra_Ativo)
    TxtVl_Compra_Ativo.BackColor = &H80000016
End Sub
Private Sub TxtVl_Compra_Ativo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Compra_Ativo_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Compra_Ativo_LostFocus()
    TxtVl_Compra_Ativo.BackColor = &H80000005
    If Len(TxtVl_Compra_Ativo) <> 0 Then
        TxtVl_Compra_Ativo = MFormat(TxtVl_Compra_Ativo, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Receitas_GotFocus()
    TxtVl_Receitas.SelStart = 0
    TxtVl_Receitas.SelLength = Len(TxtVl_Receitas)
    TxtVl_Receitas.BackColor = &H80000016
End Sub
Private Sub TxtVl_Receitas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Receitas_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Receitas_LostFocus()
    TxtVl_Receitas.BackColor = &H80000005
    If Len(TxtVl_Receitas) <> 0 Then
        TxtVl_Receitas = MFormat(TxtVl_Receitas, "999999999999#,##")
    End If
End Sub
Private Sub TxtTot_Ativo_GotFocus()
    TxtTot_Ativo.SelStart = 0
    TxtTot_Ativo.SelLength = Len(TxtTot_Ativo)
    TxtTot_Ativo.BackColor = &H80000016
End Sub
Private Sub TxtTot_Ativo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTot_Ativo_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTot_Ativo_LostFocus()
    TxtTot_Ativo.BackColor = &H80000005
    If Len(TxtTot_Ativo) <> 0 Then
        TxtTot_Ativo = MFormat(TxtTot_Ativo, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Folha_GotFocus()
    TxtVl_Folha.SelStart = 0
    TxtVl_Folha.SelLength = Len(TxtVl_Folha)
    TxtVl_Folha.BackColor = &H80000016
End Sub
Private Sub TxtVl_Folha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Folha_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Folha_LostFocus()
    TxtVl_Folha.BackColor = &H80000005
    If Len(TxtVl_Folha) <> 0 Then
        TxtVl_Folha = MFormat(TxtVl_Folha, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Aliq_Red_GotFocus()
    TxtVl_Aliq_Red.SelStart = 0
    TxtVl_Aliq_Red.SelLength = Len(TxtVl_Aliq_Red)
    TxtVl_Aliq_Red.BackColor = &H80000016
End Sub
Private Sub TxtVl_Aliq_Red_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVl_Aliq_Red_KeyPress(KeyAscii As Integer)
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
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVl_Aliq_Red_LostFocus()
    TxtVl_Aliq_Red.BackColor = &H80000005
    If Len(TxtVl_Aliq_Red) <> 0 Then
        TxtVl_Aliq_Red = MFormat(TxtVl_Aliq_Red, "999#,####")
    End If
End Sub
Private Sub TxtInd_Reg_Apur_GotFocus()
    TxtInd_Reg_Apur.SelStart = 0
    TxtInd_Reg_Apur.SelLength = Len(TxtInd_Reg_Apur)
    TxtInd_Reg_Apur.BackColor = &H80000016
End Sub
Private Sub TxtInd_Reg_Apur_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInd_Reg_Apur_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInd_Reg_Apur_LostFocus()
    TxtInd_Reg_Apur.BackColor = &H80000005
End Sub
Private Sub TxtInd_Aval_EstOq_GotFocus()
    TxtInd_Aval_EstOq.SelStart = 0
    TxtInd_Aval_EstOq.SelLength = Len(TxtInd_Aval_EstOq)
    TxtInd_Aval_EstOq.BackColor = &H80000016
End Sub
Private Sub TxtInd_Aval_EstOq_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInd_Aval_EstOq_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInd_Aval_EstOq_LostFocus()
    TxtInd_Aval_EstOq.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
