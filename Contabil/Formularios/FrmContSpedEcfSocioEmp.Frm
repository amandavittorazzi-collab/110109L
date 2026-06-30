VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form FrmContSpedEcfSocioEmp 
   Caption         =   "Cadastro de Sócios por Empresa"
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
   Icon            =   "FrmContSpedEcfSocioEmp.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   30
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.Frame FraQualificacao 
         Height          =   4665
         Left            =   10620
         TabIndex        =   59
         Top             =   5280
         Visible         =   0   'False
         Width           =   5625
         Begin VB.Label LblQualificacao 
            BackColor       =   &H80000018&
            Caption         =   "LblQualificacao"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4545
            Left            =   60
            TabIndex        =   60
            Top             =   120
            Width           =   5475
         End
      End
      Begin VB.CommandButton CmdQualifEmp 
         Caption         =   "?"
         Height          =   255
         Left            =   2100
         TabIndex        =   58
         Top             =   2600
         Width           =   255
      End
      Begin VB.TextBox TxtQualifEmp 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   2
         TabIndex        =   28
         Top             =   2600
         Width           =   420
      End
      Begin VB.TextBox TxtNomeEmp 
         Height          =   315
         Left            =   1600
         MaxLength       =   100
         TabIndex        =   26
         ToolTipText     =   "Nome/Nome Empresarial da Pessoa Física ou Jurídica Beneficiária do Rendimento."
         Top             =   2250
         Width           =   9200
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   10
         TabIndex        =   2
         Top             =   150
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4500
         MaxLength       =   2
         TabIndex        =   56
         Top             =   150
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   10
         TabIndex        =   4
         ToolTipText     =   "Data da Movimentação Final"
         Top             =   500
         Width           =   1200
      End
      Begin VB.TextBox TxtDataAltSoc 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4500
         MaxLength       =   10
         TabIndex        =   6
         ToolTipText     =   "Alteração no Quadro Societário"
         Top             =   500
         Width           =   1200
      End
      Begin VB.TextBox TxtDataFimSoc 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7815
         MaxLength       =   10
         TabIndex        =   8
         ToolTipText     =   "Saída do Quadro Societário"
         Top             =   500
         Width           =   1200
      End
      Begin VB.TextBox TxtPais 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   3
         TabIndex        =   10
         ToolTipText     =   "País de Residência ou Domicílio da Pessoa Física ou Jurídica"
         Top             =   850
         Width           =   580
      End
      Begin VB.TextBox TxtIndQualificSocio 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   2
         TabIndex        =   12
         ToolTipText     =   "Indicador de qualificação do sócio:  PF-Pessoa Física  PJ-Pessoa Jurídica  FI-Fundo de investimento"
         Top             =   1200
         Width           =   420
      End
      Begin VB.TextBox TxtCnpjCpf 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7320
         MaxLength       =   14
         TabIndex        =   14
         ToolTipText     =   "CPF ou CNPJ do Sócio ou Titular"
         Top             =   1200
         Width           =   1680
      End
      Begin VB.TextBox TxtNomeSocio 
         Height          =   315
         Left            =   1600
         MaxLength       =   100
         TabIndex        =   16
         ToolTipText     =   "Nome/Nome empresarial do Sócio ou Titular"
         Top             =   1550
         Width           =   9200
      End
      Begin VB.TextBox TxtQualif 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1600
         MaxLength       =   2
         TabIndex        =   18
         ToolTipText     =   $"FrmContSpedEcfSocioEmp.frx":08CA
         Top             =   1900
         Width           =   420
      End
      Begin VB.TextBox TxtPercCapTot 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1600
         TabIndex        =   30
         ToolTipText     =   "Percentual Relativo à Participação da Pessoa Física ou Jurídica, Sócio ou Titular, no Capital Total"
         Top             =   2950
         Width           =   720
      End
      Begin VB.TextBox TxtPercCapVot 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1600
         TabIndex        =   32
         ToolTipText     =   "Percentual Relativo à Participação da Pessoa Física ou Jurídica, Sócio ou Titular, no Capital Votante"
         Top             =   3300
         Width           =   720
      End
      Begin VB.TextBox TxtCpfreplegal 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4500
         MaxLength       =   11
         TabIndex        =   20
         ToolTipText     =   "CPF do Representante Legal"
         Top             =   1900
         Width           =   1320
      End
      Begin VB.TextBox TxtQualifreplegal 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   8205
         MaxLength       =   2
         TabIndex        =   22
         ToolTipText     =   "Qualificação do Representante Legal:  01-Procurador 02-Curador 03-Mãe 04-Pai 05-Tutor  06-Outro "
         Top             =   1900
         Width           =   420
      End
      Begin VB.TextBox TxtIndPfpj 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10380
         MaxLength       =   2
         TabIndex        =   24
         ToolTipText     =   "Indicador da Natureza : PF-Pessoa Física  PJ-Pessoa Jurídica"
         Top             =   1900
         Width           =   420
      End
      Begin VB.TextBox TxtValorRemTrab 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4530
         TabIndex        =   34
         ToolTipText     =   "Remuneração do Trabalho"
         Top             =   2955
         Width           =   1920
      End
      Begin VB.TextBox TxtValorLucDiv 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4530
         TabIndex        =   36
         ToolTipText     =   "Lucros/Dividendos"
         Top             =   3315
         Width           =   1920
      End
      Begin VB.TextBox TxtValorJurCap 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4530
         TabIndex        =   38
         ToolTipText     =   "Juros Sobre o Capital Próprio"
         Top             =   3660
         Width           =   1920
      End
      Begin VB.TextBox TxtValorDemRend 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8925
         TabIndex        =   40
         ToolTipText     =   "Demais Rendimentos"
         Top             =   2955
         Width           =   1920
      End
      Begin VB.TextBox TxtValorIrRet 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8925
         TabIndex        =   42
         ToolTipText     =   "IR Retido na Fonte"
         Top             =   3315
         Width           =   1920
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   43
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
         TabIndex        =   44
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfSocioEmp.frx":095E
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   45
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfSocioEmp.frx":10B0
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   46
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
         TabIndex        =   47
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfSocioEmp.frx":1802
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   48
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfSocioEmp.frx":1F54
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   49
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContSpedEcfSocioEmp.frx":26A6
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   50
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   51
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10980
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
         Left            =   -90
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
               Picture         =   "FrmContSpedEcfSocioEmp.frx":2C40
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":2F5C
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":3278
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":3594
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":3E70
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":418C
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":45E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":4A34
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfSocioEmp.frx":4D50
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   53
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContSpedEcfSocioEmp.frx":506A
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1065
         Left            =   9720
         Picture         =   "FrmContSpedEcfSocioEmp.frx":5944
         Stretch         =   -1  'True
         Top             =   480
         Width           =   1125
      End
      Begin VB.Label LblQualifEmp 
         AutoSize        =   -1  'True
         Caption         =   "&Qualificação Empr.:"
         Height          =   210
         Left            =   150
         TabIndex        =   27
         Top             =   2595
         Width           =   1395
      End
      Begin VB.Label LblNomeEmp 
         AutoSize        =   -1  'True
         Caption         =   "&Nome Empresárial :"
         Height          =   210
         Left            =   150
         TabIndex        =   25
         Top             =   2250
         Width           =   1380
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   150
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   3200
         TabIndex        =   55
         Top             =   150
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4950
         TabIndex        =   57
         Top             =   150
         Width           =   5895
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   150
         TabIndex        =   3
         Top             =   500
         Width           =   420
      End
      Begin VB.Label LblDataAltSoc 
         AutoSize        =   -1  'True
         Caption         =   "&Data Alt.Soc. :"
         Height          =   210
         Left            =   3200
         TabIndex        =   5
         Top             =   500
         Width           =   1035
      End
      Begin VB.Label LblDataFimsOc 
         AutoSize        =   -1  'True
         Caption         =   "&Data Fim Soc :"
         Height          =   210
         Left            =   6465
         TabIndex        =   7
         Top             =   500
         Width           =   1035
      End
      Begin VB.Label LblPais 
         AutoSize        =   -1  'True
         Caption         =   "&Pais :"
         Height          =   210
         Left            =   150
         TabIndex        =   9
         Top             =   850
         Width           =   390
      End
      Begin VB.Label LblIndQualificSocio 
         AutoSize        =   -1  'True
         Caption         =   "&Ind.Qualific.Sócio :"
         Height          =   210
         Left            =   150
         TabIndex        =   11
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label LblCnpjCpf 
         AutoSize        =   -1  'True
         Caption         =   "&Cnpj Cpf :"
         Height          =   210
         Left            =   6465
         TabIndex        =   13
         Top             =   1200
         Width           =   705
      End
      Begin VB.Label LblNomeSocio 
         AutoSize        =   -1  'True
         Caption         =   "&Nome Sócio :"
         Height          =   210
         Left            =   150
         TabIndex        =   15
         Top             =   1550
         Width           =   945
      End
      Begin VB.Label LblQualif 
         AutoSize        =   -1  'True
         Caption         =   "&Qualificação :"
         Height          =   210
         Left            =   150
         TabIndex        =   17
         Top             =   1900
         Width           =   990
      End
      Begin VB.Label LblPercCapTot 
         AutoSize        =   -1  'True
         Caption         =   "&Perc.Cap.Tot. :"
         Height          =   210
         Left            =   150
         TabIndex        =   29
         Top             =   2950
         Width           =   1065
      End
      Begin VB.Label LblPercCapVot 
         AutoSize        =   -1  'True
         Caption         =   "&Perc.Cap.Vot :"
         Height          =   210
         Left            =   150
         TabIndex        =   31
         Top             =   3300
         Width           =   1050
      End
      Begin VB.Label LblCpfreplegal 
         AutoSize        =   -1  'True
         Caption         =   "&Cpf.Rep.Legal :"
         Height          =   210
         Left            =   3200
         TabIndex        =   19
         Top             =   1900
         Width           =   1110
      End
      Begin VB.Label LblQualifreplegal 
         AutoSize        =   -1  'True
         Caption         =   "&Qualif.Rep.Legal :"
         Height          =   210
         Left            =   6840
         TabIndex        =   21
         Top             =   1900
         Width           =   1275
      End
      Begin VB.Label LblIndPfpj 
         AutoSize        =   -1  'True
         Caption         =   "&Ind.Pf ou Pj :"
         Height          =   210
         Left            =   9360
         TabIndex        =   23
         Top             =   1900
         Width           =   885
      End
      Begin VB.Label LblValorRemTrab 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Rem.Trab. :"
         Height          =   210
         Left            =   3225
         TabIndex        =   33
         Top             =   2955
         Width           =   1260
      End
      Begin VB.Label LblValorLucDiv 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Luc.Div. :"
         Height          =   210
         Left            =   3225
         TabIndex        =   35
         Top             =   3315
         Width           =   1110
      End
      Begin VB.Label LblValorJurCap 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Jur.Cap. :"
         Height          =   210
         Left            =   3225
         TabIndex        =   37
         Top             =   3660
         Width           =   1125
      End
      Begin VB.Label LblValorDemRend 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Dem.Rend. :"
         Height          =   210
         Left            =   7530
         TabIndex        =   39
         Top             =   2955
         Width           =   1305
      End
      Begin VB.Label LblValorIrRet 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Ir.Ret. :"
         Height          =   210
         Left            =   7530
         TabIndex        =   41
         Top             =   3315
         Width           =   945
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
         TabIndex        =   54
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   52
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
Attribute VB_Name = "FrmContSpedEcfSocioEmp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblContSpedEcfSocioEmp As Recordset
Dim TblContSpedEcfSocioEmpAux As Recordset
Dim Registro As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Ativa_Botao
    '****************************************************************************************************************************
    LblQualificacao = ""
    LblQualificacao = LblQualificacao + "Qualificação da Pessoa Física ou Jurídica Beneficiária do Rendimento." + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "Se PAIS = 105 (Brasil) E IND_PF_PJ = PF:" + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "01 - Acionista Pessoa Física Domiciliado no Brasil" + Chr(13)
    LblQualificacao = LblQualificacao + "02 - Sócio Pessoa Física Domiciliado no Brasil" + Chr(13)
    LblQualificacao = LblQualificacao + "09 - Titular" + Chr(13)
    LblQualificacao = LblQualificacao + "10 - Administrador sem Vínculo Empregatício" + Chr(13)
    LblQualificacao = LblQualificacao + "11 - Diretor sem Vínculo Empregatício" + Chr(13)
    LblQualificacao = LblQualificacao + "12 - Presidente sem Vínculo Empregatício" + Chr(13)
    LblQualificacao = LblQualificacao + "13 - Administrador com Vínculo Empregatício" + Chr(13)
    LblQualificacao = LblQualificacao + "14 - Conselheiro de Administração ou Fiscal" + Chr(13)
    LblQualificacao = LblQualificacao + "15 - Diretor com Vínculo Empregatício" + Chr(13)
    LblQualificacao = LblQualificacao + "17 - Presidente com Vínculo Empregatício" + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "Se PAIS = 105 (Brasil) E IND_PF_PJ = PJ:" + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "03 - Acionista Pessoa Jurídica Domiciliado no Brasil" + Chr(13)
    LblQualificacao = LblQualificacao + "04 - Sócio Pessoa Jurídica Domiciliado no Brasil" + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "Se PAIS diferente de 105 (Brasil) E IND_PF_PJ = PF" + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "05 - Acionista Pessoa Física Residente ou Domiciliado no Exterior" + Chr(13)
    LblQualificacao = LblQualificacao + "06 - Sócio Pessoa Física Residente ou Domiciliado no Exterior" + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "Se PAIS diferente de 105 (Brasil) E IND_PF_PJ = PJ" + Chr(13)
    LblQualificacao = LblQualificacao + "" + Chr(13)
    LblQualificacao = LblQualificacao + "07 - Acionista Pessoa Jurídica Domiciliado no Exterior" + Chr(13)
    LblQualificacao = LblQualificacao + "08 - Sócio Pessoa Jurídica Domiciliado no Exterior" + Chr(13)
    '****************************************************************************************************************************
    FraQualificacao.Left = 2500
    FraQualificacao.Top = 100
    '****************************************************************************************************************************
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
    TxtDataAltSoc.Enabled = True
    TxtDataFimSoc.Enabled = True
    TxtPais.Enabled = True
    TxtIndQualificSocio.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtNomeSocio.Enabled = True
    TxtNomeEmp.Enabled = True
    TxtQualif.Enabled = True
    TxtQualifEmp.Enabled = True
    TxtPercCapTot.Enabled = True
    TxtPercCapVot.Enabled = True
    TxtCpfreplegal.Enabled = True
    TxtQualifreplegal.Enabled = True
    TxtIndPfpj.Enabled = True
    TxtValorRemTrab.Enabled = True
    TxtValorLucDiv.Enabled = True
    TxtValorJurCap.Enabled = True
    TxtValorDemRend.Enabled = True
    TxtValorIrRet.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtDataAltSoc.Enabled = False
    TxtDataFimSoc.Enabled = False
    TxtPais.Enabled = False
    TxtIndQualificSocio.Enabled = False
    TxtCnpjCpf.Enabled = False
    TxtNomeSocio.Enabled = False
    TxtNomeEmp.Enabled = False
    TxtQualif.Enabled = False
    TxtQualifEmp.Enabled = False
    TxtPercCapTot.Enabled = False
    TxtPercCapVot.Enabled = False
    TxtCpfreplegal.Enabled = False
    TxtQualifreplegal.Enabled = False
    TxtIndPfpj.Enabled = False
    TxtValorRemTrab.Enabled = False
    TxtValorLucDiv.Enabled = False
    TxtValorJurCap.Enabled = False
    TxtValorDemRend.Enabled = False
    TxtValorIrRet.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContSpedEcfSocioEmp.EOF Or TblContSpedEcfSocioEmp.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContSpedEcfSocioEmp WHERE Registro = " + MSqlStr(TblContSpedEcfSocioEmp("Registro"))
    Set TblContSpedEcfSocioEmpAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContSpedEcfSocioEmpAux("Registro"))) Then TxtRegistro = Trim(TblContSpedEcfSocioEmpAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("Empresa"))) Then TxtEmpresa = Trim(TblContSpedEcfSocioEmpAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("Data"))) Then TxtData = Trim(TblContSpedEcfSocioEmpAux("Data")) Else TxtData = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("DataAltSoc"))) Then TxtDataAltSoc = Trim(TblContSpedEcfSocioEmpAux("DataAltSoc")) Else TxtDataAltSoc = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("DataFimsOc"))) Then TxtDataFimSoc = Trim(TblContSpedEcfSocioEmpAux("DataFimsOc")) Else TxtDataFimSoc = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("Pais"))) Then TxtPais = Trim(TblContSpedEcfSocioEmpAux("Pais")) Else TxtPais = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("IndQualificSocio"))) Then TxtIndQualificSocio = Trim(TblContSpedEcfSocioEmpAux("IndQualificSocio")) Else TxtIndQualificSocio = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("CnpjCpf"))) Then TxtCnpjCpf = Trim(TblContSpedEcfSocioEmpAux("CnpjCpf")) Else TxtCnpjCpf = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("NomeSocio"))) Then TxtNomeSocio = Trim(TblContSpedEcfSocioEmpAux("NomeSocio")) Else TxtNomeSocio = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("NomeEmp"))) Then TxtNomeEmp = Trim(TblContSpedEcfSocioEmpAux("NomeEmp")) Else TxtNomeEmp = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("Qualif"))) Then TxtQualif = Trim(TblContSpedEcfSocioEmpAux("Qualif")) Else TxtQualif = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("QualifEmp"))) Then TxtQualifEmp = Trim(TblContSpedEcfSocioEmpAux("QualifEmp")) Else TxtQualifEmp = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("PercCapTot"))) Then TxtPercCapTot = MFormat(TblContSpedEcfSocioEmpAux("PercCapTot"), "99#,##")
    If Not (IsNull(TblContSpedEcfSocioEmpAux("PercCapVot"))) Then TxtPercCapVot = MFormat(TblContSpedEcfSocioEmpAux("PercCapVot"), "99#,##")
    If Not (IsNull(TblContSpedEcfSocioEmpAux("Cpfreplegal"))) Then TxtCpfreplegal = Trim(TblContSpedEcfSocioEmpAux("Cpfreplegal")) Else TxtCpfreplegal = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("Qualifreplegal"))) Then TxtQualifreplegal = Trim(TblContSpedEcfSocioEmpAux("Qualifreplegal")) Else TxtQualifreplegal = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("IndPfpj"))) Then TxtIndPfpj = Trim(TblContSpedEcfSocioEmpAux("IndPfpj")) Else TxtIndPfpj = ""
    If Not (IsNull(TblContSpedEcfSocioEmpAux("ValorRemTrab"))) Then TxtValorRemTrab = MFormat(TblContSpedEcfSocioEmpAux("ValorRemTrab"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfSocioEmpAux("ValorLucDiv"))) Then TxtValorLucDiv = MFormat(TblContSpedEcfSocioEmpAux("ValorLucDiv"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfSocioEmpAux("ValorJurCap"))) Then TxtValorJurCap = MFormat(TblContSpedEcfSocioEmpAux("ValorJurCap"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfSocioEmpAux("ValorDemRend"))) Then TxtValorDemRend = MFormat(TblContSpedEcfSocioEmpAux("ValorDemRend"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfSocioEmpAux("ValorIrRet"))) Then TxtValorIrRet = MFormat(TblContSpedEcfSocioEmpAux("ValorIrRet"), "999999999999#,##")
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
    NCpo = NCpo + 1: Cpo(NCpo) = "DataAltSoc": CpoTxt(NCpo) = TxtDataAltSoc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataFimsOc": CpoTxt(NCpo) = TxtDataFimSoc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pais": CpoTxt(NCpo) = TxtPais: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndQualificSocio": CpoTxt(NCpo) = TxtIndQualificSocio: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjCpf": CpoTxt(NCpo) = TxtCnpjCpf: CpoMas(NCpo) = "A14"
    NCpo = NCpo + 1: Cpo(NCpo) = "NomeSocio": CpoTxt(NCpo) = TxtNomeSocio: CpoMas(NCpo) = "A100"
    NCpo = NCpo + 1: Cpo(NCpo) = "NomeEmp": CpoTxt(NCpo) = TxtNomeEmp: CpoMas(NCpo) = "A100"
    NCpo = NCpo + 1: Cpo(NCpo) = "Qualif": CpoTxt(NCpo) = TxtQualif: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "QualifEmp": CpoTxt(NCpo) = TxtQualifEmp: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "PercCapTot": CpoTxt(NCpo) = TxtPercCapTot: CpoMas(NCpo) = "99#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "PercCapVot": CpoTxt(NCpo) = TxtPercCapVot: CpoMas(NCpo) = "99#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cpfreplegal": CpoTxt(NCpo) = TxtCpfreplegal: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "Qualifreplegal": CpoTxt(NCpo) = TxtQualifreplegal: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IndPfpj": CpoTxt(NCpo) = TxtIndPfpj: CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorRemTrab": CpoTxt(NCpo) = TxtValorRemTrab: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorLucDiv": CpoTxt(NCpo) = TxtValorLucDiv: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorJurCap": CpoTxt(NCpo) = TxtValorJurCap: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorDemRend": CpoTxt(NCpo) = TxtValorDemRend: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorIrRet": CpoTxt(NCpo) = TxtValorIrRet: CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContSpedEcfSocioEmp WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO ContSpedEcfSocioEmp(" + Chr(13)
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
                    SQL = SQL + MSqlDat(PFormat(CpoTxt(A), CpoMas(A)))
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
        SQL = "UPDATE ContSpedEcfSocioEmp SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    CpoDad = MSqlStr(MFormat(CpoTxt(A), CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoDad = MSqlStr(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                    CpoDad = MSqlDat(PFormat(CpoTxt(A), CpoMas(A)))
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
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtDataAltSoc = ""
    TxtDataFimSoc = ""
    TxtPais = ""
    TxtIndQualificSocio = ""
    TxtCnpjCpf = ""
    TxtNomeSocio = ""
    TxtNomeEmp = ""
    TxtQualif = ""
    TxtQualifEmp = ""
    TxtPercCapTot = ""
    TxtPercCapVot = ""
    TxtCpfreplegal = ""
    TxtQualifreplegal = ""
    TxtIndPfpj = ""
    TxtValorRemTrab = ""
    TxtValorLucDiv = ""
    TxtValorJurCap = ""
    TxtValorDemRend = ""
    TxtValorIrRet = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtData  = "" Then TxtData.SetFocus : Exit Sub
        'If TxtDataAltSoc  = "" Then TxtDataAltSoc.SetFocus : Exit Sub
        'If TxtDataFimsOc  = "" Then TxtDataFimsOc.SetFocus : Exit Sub
        'If TxtPais  = "" Then TxtPais.SetFocus : Exit Sub
        'If TxtIndQualificSocio  = "" Then TxtIndQualificSocio.SetFocus : Exit Sub
        'If TxtCnpjCpf  = "" Then TxtCnpjCpf.SetFocus : Exit Sub
        'If TxtNomeSocio  = "" Then TxtNomeSocio.SetFocus : Exit Sub
        'If TxtNomeEmp  = "" Then TxtNomeEmp.SetFocus : Exit Sub
        'If TxtQualif  = "" Then TxtQualif.SetFocus : Exit Sub
        'If TxtQualifEmp  = "" Then TxtQualifEmp.SetFocus : Exit Sub
        'If TxtPercCapTot  = "" Then TxtPercCapTot.SetFocus : Exit Sub
        'If TxtPercCapVot  = "" Then TxtPercCapVot.SetFocus : Exit Sub
        'If TxtCpfreplegal  = "" Then TxtCpfreplegal.SetFocus : Exit Sub
        'If TxtQualifreplegal  = "" Then TxtQualifreplegal.SetFocus : Exit Sub
        'If TxtIndPfpj  = "" Then TxtIndPfpj.SetFocus : Exit Sub
        'If TxtValorRemTrab  = "" Then TxtValorRemTrab.SetFocus : Exit Sub
        'If TxtValorLucDiv  = "" Then TxtValorLucDiv.SetFocus : Exit Sub
        'If TxtValorJurCap  = "" Then TxtValorJurCap.SetFocus : Exit Sub
        'If TxtValorDemRend  = "" Then TxtValorDemRend.SetFocus : Exit Sub
        'If TxtValorIrRet  = "" Then TxtValorIrRet.SetFocus : Exit Sub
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
        Imprimir.ReportFileName = CaminhoRelatorio + "ContSpedEcfSocioEmp.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContSpedEcfSocioEmp"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContSpedEcfSocioEmp.Show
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
            SQL = "SELECT Registro FROM ContSpedEcfSocioEmp WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblContSpedEcfSocioEmp = AbreTabela.SqlSELECT(SQL)
            If Not (TblContSpedEcfSocioEmp.EOF) Then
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
    TblContSpedEcfSocioEmp.MoveFirst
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
    If TblContSpedEcfSocioEmp.BOF Then Exit Sub
    TblContSpedEcfSocioEmp.MovePrevious
    If TblContSpedEcfSocioEmp.BOF Then Exit Sub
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
    If TblContSpedEcfSocioEmp.EOF Then Exit Sub
    TblContSpedEcfSocioEmp.MoveNext
    If TblContSpedEcfSocioEmp.EOF Then Exit Sub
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
    TblContSpedEcfSocioEmp.MoveLast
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
    Navega.SelStart = TblContSpedEcfSocioEmp.AbsolutePosition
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
    TblContSpedEcfSocioEmp.MoveFirst
    TblContSpedEcfSocioEmp.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContSpedEcfSocioEmp"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContSpedEcfSocioEmp"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblContSpedEcfSocioEmp = AbreTabela.SqlSELECT(SQL)
    TblContSpedEcfSocioEmp.MoveFirst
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
    SQL = "SELECT Count(*) FROM ContSpedEcfSocioEmp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContSpedEcfSocioEmp"
    SQ = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblContSpedEcfSocioEmp = AbreTabela.SqlSELECT(SQL)
    TblContSpedEcfSocioEmp.MoveFirst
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
        SQL = SQL + "  FROM ContSpedEcfSocioEmp" + Chr(13)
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
            SQL = " SELECT MAX(Registro)" + Chr(13)
            SQL = SQL + "  FROM ContSpedEcfSocioEmp" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtRegistro = TblWorkEmp("Empresa") + Mid(PFormat(MVal(TblCons(0)) + 1, "##########"), 3)
            Set TblCons = Nothing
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
        FrmGridContSpedEcfSocioEmp.Show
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
        Sendkeys "{TAB}"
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
    SQL = "SELECT Registro FROM ContSpedEcfSocioEmp WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblContSpedEcfSocioEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblContSpedEcfSocioEmp.EOF) Then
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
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
Private Sub TxtDataAltSoc_GotFocus()
    If TxtRegistro <> "" And (TxtDataAltSoc = "" Or Val(TxtDataAltSoc) = 0) Then
        TxtDataAltSoc = CStr(TblWorkEmp("Data"))
    End If
    TxtDataAltSoc.SelStart = 0
    TxtDataAltSoc.SelLength = Len(TxtDataAltSoc)
    TxtDataAltSoc.BackColor = &H80000016
End Sub
Private Sub TxtDataAltSoc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataAltSoc_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDataAltSoc_LostFocus()
    TxtDataAltSoc.BackColor = &H80000005
    If Len(TxtDataAltSoc) <> 0 Then
        Set Foco = Me.TxtDataAltSoc
        TxtDataAltSoc = MFormat(TxtDataAltSoc, "##/##/####")
    End If
End Sub
Private Sub TxtDataFimsOc_GotFocus()
    If TxtRegistro <> "" And (TxtDataFimSoc = "" Or Val(TxtDataFimSoc) = 0) Then
        TxtDataFimSoc = CStr(TblWorkEmp("Data"))
    End If
    TxtDataFimSoc.SelStart = 0
    TxtDataFimSoc.SelLength = Len(TxtDataFimSoc)
    TxtDataFimSoc.BackColor = &H80000016
End Sub
Private Sub TxtDataFimsOc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataFimsOc_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDataFimsOc_LostFocus()
    TxtDataFimSoc.BackColor = &H80000005
    If Len(TxtDataFimSoc) <> 0 Then
        Set Foco = Me.TxtDataFimSoc
        TxtDataFimSoc = PFormat(TxtDataFimSoc, "##/##/####")
    End If
End Sub
Private Sub TxtPais_GotFocus()
    If MVal(TxtPais) = 0 Then TxtPais = "105"
    TxtPais.SelStart = 0
    TxtPais.SelLength = Len(TxtPais)
    TxtPais.BackColor = &H80000016
End Sub
Private Sub TxtPais_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPais_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPais_LostFocus()
    TxtPais.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtPais) <> 0 Then
        TxtPais = MFormat(TxtPais, "###")
    End If
End Sub
Private Sub TxtIndQualificSocio_GotFocus()
    TxtIndQualificSocio.SelStart = 0
    TxtIndQualificSocio.SelLength = Len(TxtIndQualificSocio)
    TxtIndQualificSocio.BackColor = &H80000016
End Sub
Private Sub TxtIndQualificSocio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndQualificSocio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If Not (KeyAscii = Asc("P") Or KeyAscii = Asc("F") Or KeyAscii = Asc("J") Or KeyAscii = Asc("I")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndQualificSocio_LostFocus()
    TxtIndQualificSocio.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtIndQualificSocio) <> 0 Then
       If Not (TxtIndQualificSocio = "PF" Or TxtIndQualificSocio = "PJ" Or TxtIndQualificSocio = "FI") Then
          TxtIndQualificSocio.SetFocus
       End If
    End If
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    TxtCnpjCpf.BackColor = &H80000005
    If TxtCnpjCpf <> "" Then
        GetCgcCpf = TxtCnpjCpf
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCnpjCpf.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtNomeSocio_GotFocus()
    TxtNomeSocio.SelStart = 0
    TxtNomeSocio.SelLength = Len(TxtNomeSocio)
    TxtNomeSocio.BackColor = &H80000016
End Sub
Private Sub TxtNomeSocio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeSocio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNomeEmp_GotFocus()
    '****************************************************************************************************************************
    If TxtNomeEmp = "" Then
       SQL = "SELECT Nome FROM CadEmpresa WHERE Codigo = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "Contabilidade"))
       Set TblCons = AbreTabela.SqlSELECT(SQL)
       TxtNomeEmp = TblCons("Nome")
       Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    TxtNomeEmp.SelStart = 0
    TxtNomeEmp.SelLength = Len(TxtNomeEmp)
    TxtNomeEmp.BackColor = &H80000016
End Sub
Private Sub TxtNomeEmp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNomeEmp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNomeEmp_LostFocus()
    TxtNomeEmp.BackColor = &H80000005
End Sub
Private Sub TxtNomeSocio_LostFocus()
    TxtNomeSocio.BackColor = &H80000005
End Sub
Private Sub TxtQualif_GotFocus()
    TxtQualif.SelStart = 0
    TxtQualif.SelLength = Len(TxtQualif)
    TxtQualif.BackColor = &H80000016
End Sub
Private Sub TxtQualif_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtQualif = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtQualif
        FrmGridQualif.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualif_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualif_LostFocus()
    TxtQualif.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtQualif) <> 0 Then
        TxtQualif = MFormat(TxtQualif, "##")
        If Not (TxtQualif = "01" Or TxtQualif = "02" Or TxtQualif = "09") Then
          TxtQualif.SetFocus
       End If
    End If
End Sub
Private Sub TxtQualifEmp_GotFocus()
    TxtQualifEmp.SelStart = 0
    TxtQualifEmp.SelLength = Len(TxtQualifEmp)
    TxtQualifEmp.BackColor = &H80000016
End Sub
Private Sub TxtQualifEmp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtQualifEmp = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtQualifEmp
        FrmGridQualifEmp.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualifEmp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualifEmp_LostFocus()
    TxtQualifEmp.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtQualifEmp) <> 0 Then
        TxtQualifEmp = MFormat(TxtQualifEmp, "##")
        If TxtQualifEmp < "01" Or TxtQualifEmp > "17" Then
          TxtQualifEmp.SetFocus
       End If
    End If
End Sub
Private Sub CmdQualifEmp_Click()
    If TxtRegistro = "" Then Exit Sub
    If FraQualificacao.Visible = False Then FraQualificacao.Visible = True: Exit Sub
    If FraQualificacao.Visible = True Then FraQualificacao.Visible = False: Exit Sub
End Sub
Private Sub TxtPercCapTot_GotFocus()
    TxtPercCapTot.SelStart = 0
    TxtPercCapTot.SelLength = Len(TxtPercCapTot)
    TxtPercCapTot.BackColor = &H80000016
End Sub
Private Sub TxtPercCapTot_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPercCapTot_KeyPress(KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPercCapTot_LostFocus()
    TxtPercCapTot.BackColor = &H80000005
    If Len(TxtPercCapTot) <> 0 Then
        TxtPercCapTot = MFormat(TxtPercCapTot, "99#,##")
    End If
End Sub
Private Sub TxtPercCapVot_GotFocus()
    TxtPercCapVot.SelStart = 0
    TxtPercCapVot.SelLength = Len(TxtPercCapVot)
    TxtPercCapVot.BackColor = &H80000016
End Sub
Private Sub TxtPercCapVot_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPercCapVot_KeyPress(KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtPercCapVot_LostFocus()
    TxtPercCapVot.BackColor = &H80000005
    If Len(TxtPercCapVot) <> 0 Then
        TxtPercCapVot = MFormat(TxtPercCapVot, "99#,##")
    End If
End Sub
Private Sub TxtCpfreplegal_GotFocus()
    TxtCpfreplegal.SelStart = 0
    TxtCpfreplegal.SelLength = Len(TxtCpfreplegal)
    TxtCpfreplegal.BackColor = &H80000016
End Sub
Private Sub TxtCpfreplegal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCpfreplegal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCpfreplegal_LostFocus()
    TxtCpfreplegal.BackColor = &H80000005
    If TxtCpfreplegal <> "" Then
        GetCgcCpf = TxtCpfreplegal
        MsgInvCgcCpf = True
        ValidarCgcCpf
        If InvCgcCpf = True Then
            TxtCpfreplegal.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtQualifreplegal_GotFocus()
    TxtQualifreplegal.SelStart = 0
    TxtQualifreplegal.SelLength = Len(TxtQualifreplegal)
    TxtQualifreplegal.BackColor = &H80000016
End Sub
Private Sub TxtQualifreplegal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtQualifreplegal = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtQualifreplegal
        FrmGridQualifreplegal.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtQualifreplegal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQualifreplegal_LostFocus()
    TxtQualifreplegal.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtQualifreplegal) <> 0 Then
        TxtQualifreplegal = MFormat(TxtQualifreplegal, "##")
        If TxtQualifreplegal < "01" Or TxtQualifreplegal > "06" Then
          TxtQualifreplegal.SetFocus
        End If
    End If
End Sub
Private Sub TxtIndPfpj_GotFocus()
    TxtIndPfpj.SelStart = 0
    TxtIndPfpj.SelLength = Len(TxtIndPfpj)
    TxtIndPfpj.BackColor = &H80000016
End Sub
Private Sub TxtIndPfpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIndPfpj = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtIndPfpj
        FrmGridIndPfpj.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIndPfpj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If Not (KeyAscii = Asc("P") Or KeyAscii = Asc("F") Or KeyAscii = Asc("J")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIndPfpj_LostFocus()
    TxtIndPfpj.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtIndPfpj) <> 0 Then
       If Not (TxtIndPfpj = "PF" Or TxtIndPfpj = "PJ") Then
          TxtIndPfpj.SetFocus
       End If
    End If
End Sub
Private Sub TxtValorRemTrab_GotFocus()
    TxtValorRemTrab.SelStart = 0
    TxtValorRemTrab.SelLength = Len(TxtValorRemTrab)
    TxtValorRemTrab.BackColor = &H80000016
End Sub
Private Sub TxtValorRemTrab_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorRemTrab_KeyPress(KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorRemTrab_LostFocus()
    TxtValorRemTrab.BackColor = &H80000005
    If Len(TxtValorRemTrab) <> 0 Then
        TxtValorRemTrab = MFormat(TxtValorRemTrab, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorLucDiv_GotFocus()
    TxtValorLucDiv.SelStart = 0
    TxtValorLucDiv.SelLength = Len(TxtValorLucDiv)
    TxtValorLucDiv.BackColor = &H80000016
End Sub
Private Sub TxtValorLucDiv_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorLucDiv_KeyPress(KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorLucDiv_LostFocus()
    TxtValorLucDiv.BackColor = &H80000005
    If Len(TxtValorLucDiv) <> 0 Then
        TxtValorLucDiv = MFormat(TxtValorLucDiv, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorJurCap_GotFocus()
    TxtValorJurCap.SelStart = 0
    TxtValorJurCap.SelLength = Len(TxtValorJurCap)
    TxtValorJurCap.BackColor = &H80000016
End Sub
Private Sub TxtValorJurCap_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorJurCap_KeyPress(KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorJurCap_LostFocus()
    TxtValorJurCap.BackColor = &H80000005
    If Len(TxtValorJurCap) <> 0 Then
        TxtValorJurCap = MFormat(TxtValorJurCap, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorDemRend_GotFocus()
    TxtValorDemRend.SelStart = 0
    TxtValorDemRend.SelLength = Len(TxtValorDemRend)
    TxtValorDemRend.BackColor = &H80000016
End Sub
Private Sub TxtValorDemRend_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorDemRend_KeyPress(KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorDemRend_LostFocus()
    TxtValorDemRend.BackColor = &H80000005
    If Len(TxtValorDemRend) <> 0 Then
        TxtValorDemRend = MFormat(TxtValorDemRend, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorIrRet_GotFocus()
    TxtValorIrRet.SelStart = 0
    TxtValorIrRet.SelLength = Len(TxtValorIrRet)
    TxtValorIrRet.BackColor = &H80000016
End Sub
Private Sub TxtValorIrRet_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorIrRet_KeyPress(KeyAscii As Integer)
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorIrRet_LostFocus()
    TxtValorIrRet.BackColor = &H80000005
    If Len(TxtValorIrRet) <> 0 Then
        TxtValorIrRet = MFormat(TxtValorIrRet, "999999999999#,##")
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
