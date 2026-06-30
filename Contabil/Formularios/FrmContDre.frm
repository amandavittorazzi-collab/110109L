VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmContDre 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " DRE-Demonstrativo do  Resultado do Exercício"
   ClientHeight    =   6360
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11490
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   18
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmContDre.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6360
   ScaleWidth      =   11490
   Begin Crystal.CrystalReport Imprimir 
      Left            =   120
      Top             =   840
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
   Begin Threed.SSFrame FraPrincipal 
      Height          =   5985
      Left            =   0
      TabIndex        =   0
      Top             =   360
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   10557
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.TextBox TxtSubTitulo 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2880
         MaxLength       =   100
         TabIndex        =   4
         Top             =   600
         Width           =   8535
      End
      Begin VB.Frame FraPrevia 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4575
         Left            =   0
         TabIndex        =   29
         Top             =   480
         Width           =   11295
         Begin Threed.SSFrame FraProcessando 
            Height          =   615
            Left            =   5880
            TabIndex        =   36
            Top             =   3840
            Width           =   4695
            _Version        =   65536
            _ExtentX        =   8281
            _ExtentY        =   1085
            _StockProps     =   14
            Caption         =   " Processando.... "
            ForeColor       =   12582912
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
            ShadowStyle     =   1
            Begin VBUProgressBarControl.VBUProgress Progress1 
               Height          =   255
               Left            =   120
               Top             =   240
               Width           =   4455
               _ExtentX        =   7858
               _ExtentY        =   450
               ForeColor       =   -2147483639
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               FillColor       =   128
               Picture         =   "FrmContDre.frx":08CA
               FillStyle       =   1
               CaptionStyle    =   2
            End
         End
         Begin VB.CheckBox Check2 
            Caption         =   "&Desconsiderar Lançamentos de Encerramento nas Contas ( Lote:999999 )"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   34
            Top             =   4320
            Width           =   5655
         End
         Begin VB.CheckBox Check1 
            Caption         =   "&Emitir Relatório com Assinatura:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   33
            Top             =   4080
            Width           =   2655
         End
         Begin VB.ListBox ListaPrevia 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3360
            Left            =   120
            TabIndex        =   31
            Top             =   480
            Width           =   11055
         End
         Begin Threed.SSCommand CmdComposicao 
            Height          =   540
            Left            =   10680
            TabIndex        =   35
            ToolTipText     =   "Composição"
            Top             =   3960
            Width           =   540
            _Version        =   65536
            _ExtentX        =   952
            _ExtentY        =   952
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmContDre.frx":08E6
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            Caption         =   "PRÉVIA DO DEMONSTRATIVO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   120
            TabIndex        =   30
            Top             =   240
            Width           =   11055
         End
      End
      Begin VB.TextBox TxtTitulo 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2880
         MaxLength       =   100
         TabIndex        =   3
         Top             =   240
         Width           =   8535
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1200
         MaxLength       =   3
         TabIndex        =   2
         Top             =   240
         Width           =   480
      End
      Begin VB.Frame Frame1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   120
         TabIndex        =   21
         Top             =   3000
         Width           =   11295
         Begin VB.TextBox TxtClaFinal 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3000
            MaxLength       =   13
            TabIndex        =   13
            Top             =   1680
            Width           =   1680
         End
         Begin VB.TextBox TxtClaInicial 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1200
            MaxLength       =   13
            TabIndex        =   12
            Top             =   1680
            Width           =   1680
         End
         Begin VB.TextBox TxtLinha 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            MaxLength       =   5
            TabIndex        =   11
            Top             =   1680
            Width           =   960
         End
         Begin VB.ListBox ListaFaixas 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   885
            Left            =   120
            TabIndex        =   23
            Top             =   720
            Width           =   5775
         End
         Begin Threed.SSCommand CmdInclusao 
            Height          =   300
            Index           =   1
            Left            =   4920
            TabIndex        =   14
            ToolTipText     =   "Incluir/Alterar"
            Top             =   1680
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   0
            Picture         =   "FrmContDre.frx":0C00
         End
         Begin Threed.SSCommand CmdExclusao 
            Height          =   300
            Index           =   0
            Left            =   5280
            TabIndex        =   24
            ToolTipText     =   "Excluir"
            Top             =   1680
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BevelWidth      =   0
            Picture         =   "FrmContDre.frx":0F1A
         End
         Begin Threed.SSCommand CmdConcluir 
            Height          =   540
            Left            =   10680
            TabIndex        =   26
            ToolTipText     =   "Concluir"
            Top             =   1440
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmContDre.frx":1074
         End
         Begin Threed.SSCommand CmdOrdenar 
            Height          =   300
            Index           =   0
            Left            =   5640
            TabIndex        =   28
            ToolTipText     =   "Classificar"
            Top             =   1680
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BevelWidth      =   0
            Picture         =   "FrmContDre.frx":194E
         End
         Begin VB.Image Image1 
            Height          =   315
            Left            =   9480
            Picture         =   "FrmContDre.frx":1EE8
            Top             =   240
            Width           =   1680
         End
         Begin VB.Label lblSequencia2 
            BackStyle       =   0  'Transparent
            Caption         =   "SEQUENCIA : "
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   25
            Top             =   240
            Width           =   5775
         End
         Begin VB.Label lblLinha 
            BackColor       =   &H00FFFF00&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " LINHA      CLASS.INICIAL    CLASS.FINAL"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   22
            Top             =   480
            Width           =   5775
         End
      End
      Begin VB.Frame FraSequencia 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   120
         TabIndex        =   18
         Top             =   960
         Width           =   11295
         Begin VB.TextBox TxtGrau 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2040
            MaxLength       =   5
            TabIndex        =   7
            Top             =   1560
            Width           =   480
         End
         Begin VB.TextBox TxtElementar 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1440
            MaxLength       =   5
            TabIndex        =   6
            Top             =   1560
            Width           =   480
         End
         Begin VB.TextBox TxtDescricao 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2640
            MaxLength       =   50
            TabIndex        =   8
            Top             =   1560
            Width           =   7455
         End
         Begin VB.TextBox TxtSequencia 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            MaxLength       =   5
            TabIndex        =   5
            Top             =   1560
            Width           =   1200
         End
         Begin VB.ListBox ListaSequencia 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   120
            TabIndex        =   19
            Top             =   480
            Width           =   11055
         End
         Begin Threed.SSCommand CmdInclusao 
            Height          =   300
            Index           =   0
            Left            =   10200
            TabIndex        =   9
            ToolTipText     =   "Incluir/Alterar"
            Top             =   1560
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   0
            Picture         =   "FrmContDre.frx":223F
         End
         Begin Threed.SSCommand CmdExclusao 
            Height          =   300
            Index           =   1
            Left            =   10560
            TabIndex        =   10
            ToolTipText     =   "Excluir"
            Top             =   1560
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   0
            Picture         =   "FrmContDre.frx":2559
         End
         Begin Threed.SSCommand CmdOrdenar 
            Height          =   300
            Index           =   1
            Left            =   10920
            TabIndex        =   27
            ToolTipText     =   "Classificar"
            Top             =   1560
            Width           =   300
            _Version        =   65536
            _ExtentX        =   529
            _ExtentY        =   529
            _StockProps     =   78
            BevelWidth      =   0
            Picture         =   "FrmContDre.frx":26B3
         End
         Begin VB.Label lblSequencia 
            BackColor       =   &H00FFFF00&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "SEQUENCIAL   ELEM  GRAU  DESCRIÇÃO"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   20
            Top             =   240
            Width           =   11055
         End
      End
      Begin VB.Label lblAguarde 
         Alignment       =   2  'Center
         BackColor       =   &H00C00000&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   120
         TabIndex        =   32
         Top             =   5520
         Width           =   11295
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Sub Titulo :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2040
         TabIndex        =   17
         Top             =   600
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Titulo :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2040
         TabIndex        =   16
         Top             =   240
         Width           =   495
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   240
         Width           =   600
      End
   End
   Begin MSComctlLib.ImageList ImlOpcoes 
      Left            =   0
      Top             =   6000
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":2C4D
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":2F69
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":3285
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":35A1
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":3E7D
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":4199
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":45ED
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmContDre.frx":4A41
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Height          =   360
      Left            =   0
      TabIndex        =   1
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
            Enabled         =   0   'False
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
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
Attribute VB_Name = "FrmContDre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim MaxRegistro As String, sSequencia As String
Private Sub CmdComposicao_Click()
    Gera_Previa
    CmdComposicao.SetFocus
End Sub
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    Ativa_Botao
End Sub
Private Sub Ativa_Botao()
    '****************************************************************************************************************************
    '**********************************************************  HELP  **********************************************************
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
    FraPrevia.Visible = False
    FraProcessando.Visible = False
    Limpa_Campos
    Desativa_Campos
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = True
    CmdInclusao(0).Enabled = True
    CmdInclusao(1).Enabled = True
    CmdExclusao(0).Enabled = True
    CmdExclusao(1).Enabled = True
    CmdOrdenar(0).Enabled = True
    CmdOrdenar(1).Enabled = True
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
    ListaSequencia.Enabled = True
    ListaFaixas.Enabled = True
    TxtCodigo.Enabled = True
    TxtTitulo.Enabled = True
    TxtSubTitulo.Enabled = True
    TxtSequencia.Enabled = True
    TxtElementar.Enabled = True
    TxtGrau.Enabled = True
    TxtDescricao.Enabled = True
    TxtLinha.Enabled = True
    TxtClaInicial.Enabled = True
    TxtClaFinal.Enabled = True
End Sub
Private Sub Desativa_Campos()
    ListaSequencia.Enabled = False
    ListaFaixas.Enabled = False
    TxtCodigo.Enabled = False
    TxtTitulo.Enabled = False
    TxtSubTitulo.Enabled = False
    TxtSequencia.Enabled = False
    TxtElementar.Enabled = False
    TxtGrau.Enabled = False
    TxtDescricao.Enabled = False
    TxtLinha.Enabled = False
    TxtClaInicial.Enabled = False
    TxtClaFinal.Enabled = False
End Sub
Private Sub Limpa_Campos()
    ListaSequencia.Clear
    ListaFaixas.Clear
    TxtCodigo.Text = ""
    TxtTitulo.Text = ""
    TxtSubTitulo.Text = ""
    TxtSequencia.Text = ""
    TxtGrau.Text = ""
    TxtDescricao.Text = ""
    TxtLinha.Text = ""
    TxtClaInicial.Text = ""
    TxtClaFinal.Text = ""
    lblSequencia2 = "SEQUENCIA : "
    lblSequencia2.Refresh
    lblAguarde.Visible = True
End Sub
Private Sub Mostra_Campos()
    TxtCodigo.Text = TblCons("Codigo")
    TxtTitulo.Text = TblCons("Descricao")
    TxtSubTitulo.Text = TblCons("SubTitulo")
End Sub
Private Sub CmdInclusao_Click(Index As Integer)
    If (Opcao = "A" Or Opcao = "I") Then
        If Index = 0 Then
        '***********************************************************************************************************************************
        '**********************************************************  SEQUENCIA  ************************************************************
        '***********************************************************************************************************************************
            If Trim(TxtSequencia.Text) <> "" Then
                DoEvents
                If Trim(TxtSequencia) = "" Then MsgBox "Campo Sequencia Obrigatório...", vbInformation, "Atenção...": TxtSequencia.SetFocus: Exit Sub
                If Trim(TxtElementar) = "" Then MsgBox "Campo Elementar Obrigatório...", vbInformation, "Atenção...": TxtElementar.SetFocus: Exit Sub
                If Trim(TxtGrau) = "" Then MsgBox "Campo Grau Obrigatório...", vbInformation, "Atenção...": TxtGrau.SetFocus: Exit Sub
                If Trim(TxtDescricao) = "" Then MsgBox "Campo Descricao Obrigatório...", vbInformation, "Atenção...": TxtDescricao.SetFocus: Exit Sub
                '****************************************************************************************************************************
                '**************************************************  GRAVAR  ****************************************************************
                '****************************************************************************************************************************
                SQL = "DELETE FROM ContCadDreSeq " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Empresa =" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Sequencia = " + MSqlStr(TxtSequencia.Text) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
               
                SQL = " INSERT INTO ContCadDreSeq" + Chr(13)
                SQL = SQL + " (Codigo,Sequencia,Elementar,Grau,Titulo,Empresa)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtCodigo) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtSequencia) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtElementar) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtGrau) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtDescricao) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                MsLin = ""
                MsLin = MsLin + "  " + TxtSequencia
                MsLin = MsLin + "       " + TxtElementar
                MsLin = MsLin + "     " + TxtGrau
                MsLin = MsLin + "    " + TxtDescricao
                ListaSequencia.AddItem MsLin
                ListaSequencia.Refresh
                '*****************************************************************************************************************************
                TxtSequencia.Text = ""
                TxtElementar.Text = ""
                TxtGrau.Text = ""
                TxtDescricao.Text = ""
                TxtSequencia.SetFocus
                Exit Sub
            End If
        End If
        If Index = 1 Then
        '************************************************************************************************************************************
        '*************************************************************  LINHA  **************************************************************
        '************************************************************************************************************************************
            If Trim(TxtLinha) <> "" Then
                DoEvents
                If Val(Mid(lblSequencia2.Caption, 13, 5)) = 0 Then
                    MsgBox "Nenhuma Sequencia selecionada no sistema", vbInformation, "Atenção..."
                    Exit Sub
                End If
                StrSeq = Mid(lblSequencia2.Caption, 13, 5)
                If Trim(TxtLinha) = "" Then MsgBox "Campo Linha Obrigatório...", vbInformation, "Atenção...": TxtLinha.SetFocus: Exit Sub
                If Trim(TxtClaInicial) = "" Then MsgBox "Campo Classe Inicial Obrigatório...", vbInformation, "Atenção...": TxtClaInicial.SetFocus: Exit Sub
                If Trim(TxtClaFinal) = "" Then MsgBox "Campo Classe Final Obrigatório...", vbInformation, "Atenção...": TxtClaFinal.SetFocus: Exit Sub
                '****************************************************************************************************************************
                '*****************************************************  LINHA  **************************************************************
                '****************************************************************************************************************************
                SQL = "DELETE FROM ContCadDreItem " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Empresa =" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Sequencia = " + MSqlStr(StrSeq) + Chr(13)
                SQL = SQL + " AND " + Chr(13)
                SQL = SQL + " Linha = " + MSqlStr(TxtLinha.Text) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************
                SQL = " INSERT INTO ContCadDreItem " + Chr(13)
                SQL = SQL + " (Codigo,Sequencia,Linha,Inicial,Final,Empresa)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtCodigo) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(StrSeq) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtLinha) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtClaInicial) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtClaFinal) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************
                MsLin = ""
                MsLin = MsLin + " " + TxtLinha
                MsLin = MsLin + "     " + TxtClaInicial
                MsLin = MsLin + "    " + TxtClaFinal
                ListaFaixas.AddItem MsLin
                ListaFaixas.Refresh
                '******************************************************************************************************************************
                TxtLinha.Text = ""
                TxtClaInicial.Text = ""
                TxtClaFinal.Text = ""
                TxtLinha.SetFocus
                Exit Sub
            End If
        End If
    End If
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub ListaSequencia_Click()
    DoEvents
    lblSequencia2.Caption = "SEQUENCIA : " + Mid(ListaSequencia.List(ListaSequencia.ListIndex), 3, 5)
    lblSequencia.Refresh
    If (Opcao = "I" Or Opcao = "V" Or Opcao = "A") Then
        ListaFaixas.Clear
        ListaFaixas.Refresh
        Lista_Faixas
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        DoEvents
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        DoEvents
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        DoEvents
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        DoEvents
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdConsultar" Then
        Opcao = "C"
        Desativa_Botao
        DoEvents
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        lblAguarde.Visible = True
        lblAguarde.Caption = "Aguarde!! - Processando Relatório..."
        lblAguarde.Refresh
        GeraRelatorio
        Imprimir.Connect = ";UID=" + Usuariooracle + ";PWD=" + SenhaOracle + ";DSN=" + ServicoOracle
        If Check1.Value = 0 Then Imprimir.ReportFileName = CaminhoRelatorio + "ContCadDreRel.Rpt"
        If Check1.Value = 1 Then Imprimir.ReportFileName = CaminhoRelatorio + "ContCadDreRelII.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório do Cadastro de Movimento da Dre"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        lblAguarde.Caption = ""
        lblAguarde.Refresh
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContCusTipoMovimento.Show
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
End Sub
Private Sub TxtClaFinal_GotFocus()
    If TxtClaFinal.Text = "Classificacao" Then TxtClaFinal.Text = ""
    TxtClaFinal.SelStart = 0
    TxtClaFinal.SelLength = Len(TxtClaFinal)
    TxtClaFinal.BackColor = &H80000016
End Sub
Private Sub TxtClaFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtClaFinal = ""
        Transfer = "Classificacao"
        FocoPoint = True
        Set Foco = Me.TxtClaFinal
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtClaFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtClaFinal_LostFocus()
    TxtClaFinal.BackColor = &H80000018
    If Trim(TxtClaFinal.Text) = "" And Trim(TxtClaInicial.Text) <> "" Then
        TxtClaFinal.Text = TxtClaInicial.Text
        TxtClaFinal.SetFocus
        Exit Sub
    End If
    If Trim(TxtClaFinal.Text) <> "" Then
        sClIni = Left(TxtClaInicial.Text, 11)
        sClFim = Left(TxtClaFinal.Text, 11)
        If Val(sClFim) < Val(sClIni) Then
            MsgBox "Conta Final inferior a Conta Inicial, Verifique...", vbInformation, "Atenção..."
            TxtClaFinal.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtClaInicial_GotFocus()
    If TxtClaInicial = "Classificacao" Then TxtClaInicial = ""
    TxtClaInicial.SelStart = 0
    TxtClaInicial.SelLength = Len(TxtClaInicial)
    TxtClaInicial.BackColor = &H80000016
End Sub
Private Sub TxtClaInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtClaInicial = ""
        Transfer = "Classificacao"
        FocoPoint = True
        Set Foco = Me.TxtClaInicial
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtClaInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtClaInicial_LostFocus()
    TxtClaInicial.BackColor = &H80000018
End Sub
Private Sub TxtCodigo_GotFocus()
    If TxtCodigo.Text = "" And Opcao = "" Then Exit Sub
    If TxtClaInicial = "Classificacao" Then TxtClaInicial = ""
    If Opcao = "I" Then
        SQL = "SELECT Max(Codigo) FROM ContCadDre" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If Not IsNull(TblCons(0)) Then
                MaxRegistro = TblCons(0) + 1
            Else
                MaxRegistro = 1
            End If
        Else
            MaxRegistro = 1
        End If
        Set TblCons = Nothing
        TxtCodigo = Format(MaxRegistro, "000")
    End If
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    If Trim(TxtCodigo) = "" Then Exit Sub
    TxtCodigo = Format(TxtCodigo, "000")
    If Opcao = "I" Then
        SQL = "SELECT * FROM ContCadDre" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtCodigo.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
    End If
    If Opcao = "E" Then
        SQL = "SELECT * FROM ContCadDre" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            Limpa_Campos
            Mostra_Campos
            Set TblCons = Nothing
            Lista_Sequencias
            lblSequencia2.Caption = "SEQUENCIA : " + Mid(ListaSequencia.List(0), 3, 5)
            Lista_Faixas
            R = MsgBox("Confirma Exclusão do DRE...", vbYesNo, "Mensagem")
            Select Case R
                Case VbMsgBoxResult.vbYes
                    '**************************************************************************************
                    '******************************* Exclusão Dre *****************************************
                    '**************************************************************************************
                    SQL = "DELETE FROM ContCadDre" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '**************************************************************************************
                    '******************************* Exclusão Sequencia ***********************************
                    '**************************************************************************************
                    SQL = "DELETE FROM ContCadDreSeq" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '**************************************************************************************
                    '******************************* Exclusão Faixas **************************************
                    '**************************************************************************************
                    SQL = "DELETE FROM ContCadDreItem" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                    SQL = SQL + " AND " + Chr(13)
                    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '**************************************************************************************
                    MsgBox "DRE : " + TxtCodigo + " Excluido com Sucesso...", vbInformation, "Atenção..."
                    Ativa_Botao
                    Limpa_Campos
                    TxtTitulo.BackColor = &H80000005
                    '**************************************************************************************
                Case VbMsgBoxResult.vbNo
                    Ativa_Botao
                    Limpa_Campos
                    TxtTitulo.BackColor = &H80000005
                    Exit Sub
            End Select
        Else
            MsgBox "Dre não existe no sistema...", vbInformation, "Atenção..."
            Limpa_Campos
            TxtCodigo.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
    End If
    If Opcao = "A" Then
        SQL = "SELECT * FROM ContCadDre" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            Limpa_Campos
            Mostra_Campos
            Set TblCons = Nothing
            Lista_Sequencias
            lblSequencia2.Caption = "SEQUENCIA : " + Mid(ListaSequencia.List(0), 3, 5)
            Lista_Faixas
        Else
            MsgBox "Dre não existe no sistema...", vbInformation, "Atenção..."
            Limpa_Campos
            TxtCodigo.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
    End If
    If Opcao = "V" Then
        SQL = "SELECT * FROM ContCadDre" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            Limpa_Campos
            Mostra_Campos
            Set TblCons = Nothing
            Lista_Sequencias
            lblSequencia2.Caption = "SEQUENCIA : " + Mid(ListaSequencia.List(0), 3, 5)
            Lista_Faixas
            CmdInclusao(0).Enabled = False
            CmdInclusao(1).Enabled = False
            CmdExclusao(0).Enabled = False
            CmdExclusao(1).Enabled = False
            CmdOrdenar(0).Enabled = False
            CmdOrdenar(1).Enabled = False
        Else
            MsgBox "Dre não existe no sistema...", vbInformation, "Atenção..."
            Limpa_Campos
            TxtCodigo.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
    End If
    If Opcao = "C" Then
        SQL = "SELECT * FROM ContCadDre" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            Limpa_Campos
            Mostra_Campos
            FraPrevia.Left = 120
            FraPrevia.Top = 840
            FraPrevia.Visible = True
            ListaPrevia.SetFocus
            Set TblCons = Nothing
            TlbOpcoes.Buttons(7).Enabled = True
            CmdComposicao.SetFocus
            Exit Sub
        Else
            ListaPrevia.Clear
            MsgBox "Dre não existe no sistema...", vbInformation, "Atenção..."
            Limpa_Campos
            TxtCodigo.SetFocus
            Set TblCons = Nothing
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtDescricao_GotFocus()
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0: SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000018
End Sub
Private Sub TxtElementar_GotFocus()
    TxtElementar.SelStart = 0
    TxtElementar.SelLength = Len(TxtElementar)
    TxtElementar.BackColor = &H80000016
End Sub
Private Sub TxtElementar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtElementar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If Not (KeyAscii = Asc("B") Or KeyAscii = Asc("E")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtElementar_LostFocus()
    TxtElementar.BackColor = &H80000018
End Sub
Private Sub TxtGrau_GotFocus()
    TxtGrau.SelStart = 0
    TxtGrau.SelLength = Len(TxtGrau)
    TxtGrau.BackColor = &H80000016
End Sub
Private Sub TxtGrau_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGrau_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("1") Or KeyAscii > Asc("5") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGrau_LostFocus()
    TxtGrau.BackColor = &H80000018
End Sub
Private Sub TxtLinha_GotFocus()
    TxtLinha.SelStart = 0
    TxtLinha.SelLength = Len(TxtLinha)
    TxtLinha.BackColor = &H80000016
End Sub
Private Sub TxtLinha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLinha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        TxtLinha.Text = ""
        TxtClaInicial.Text = ""
        TxtClaFinal.Text = ""
        ListaFaixas.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLinha_LostFocus()
    TxtLinha.BackColor = &H80000018
    If Opcao = "" Or Trim(TxtLinha.Text) = "" Then Exit Sub
    TxtLinha.Text = Format(TxtLinha.Text, "00000")
    If (Opcao = "I" Or Opcao = "A") Then
        StrSeq = Mid(lblSequencia2.Caption, 13, 5)
        SQL = "SELECT Linha FROM ContCadDreItem" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Sequencia = " + MSqlStr(StrSeq) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Linha = " + MSqlStr(TxtLinha.Text) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Linha: " + TxtLinha.Text & " já existe na Sequencia: " + StrSeq, vbInformation, "Atenção..."
            TxtLinha.Text = ""
            TxtLinha.SelStart = 0
            TxtLinha.SelLength = Len(TxtLinha)
            TxtLinha.BackColor = &H80000016
            TxtLinha.SetFocus
            Exit Sub
        End If
        Set TblCons = Nothing
    End If
    TxtLinha.BackColor = &H80000018
End Sub
Private Sub TxtSequencia_GotFocus()
    TxtSequencia.SelStart = 0
    TxtSequencia.SelLength = Len(TxtSequencia)
    TxtSequencia.BackColor = &H80000016
End Sub
Private Sub TxtSequencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSequencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        TxtSequencia.Text = ""
        TxtElementar.Text = ""
        TxtGrau.Text = ""
        TxtDescricao.Text = ""
        ListaSequencia.SetFocus
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSequencia_LostFocus()
    TxtSequencia.BackColor = &H80000018
    If Opcao = "" Or Trim(Me.TxtSequencia.Text) = "" Then Exit Sub
    TxtSequencia.Text = Format(TxtSequencia.Text, "00000")
    If (Opcao = "I" Or Opcao = "A") Then
        SQL = "SELECT Sequencia FROM ContCadDreSeq" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Sequencia = " + MSqlStr(TxtSequencia.Text) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            MsgBox "Sequencia: " + TxtSequencia.Text & " já existe na DRE...", vbInformation, "Atenção..."
            TxtSequencia.Text = ""
            TxtSequencia.SelStart = 0
            TxtSequencia.SelLength = Len(TxtSequencia)
            TxtSequencia.BackColor = &H80000016
            TxtSequencia.SetFocus
            Exit Sub
        End If
        Set TblCons = Nothing
    End If
    TxtSequencia.BackColor = &H80000018
End Sub
Private Sub TxtSubTitulo_GotFocus()
    TxtSubTitulo.SelStart = 0
    TxtSubTitulo.SelLength = Len(TxtSubTitulo)
    TxtSubTitulo.BackColor = &H80000016
End Sub
Private Sub TxtSubTitulo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSubTitulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0: SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSubTitulo_LostFocus()
    TxtSubTitulo.BackColor = &H80000005
    If Opcao = "I" Then
        R = MsgBox("Confirma Plano do DRE...", vbYesNo, "Mensagem")
        Select Case R
            Case VbMsgBoxResult.vbYes
                SQL = " INSERT INTO ContCadDre" + Chr(13)
                SQL = SQL + " (Codigo,Descricao,SubTitulo,Empresa)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtCodigo.Text) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtTitulo.Text) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TxtSubTitulo.Text) + "," + Chr(13)
                SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            Case VbMsgBoxResult.vbNo
                Ativa_Botao
                Desativa_Campos
                Limpa_Campos
                Opcao = ""
                Exit Sub
        End Select
    End If
    If Opcao = "A" Then
        R = MsgBox("Confirma Alteracao de Plano do DRE...", vbYesNo, "Mensagem")
        Select Case R
            Case VbMsgBoxResult.vbYes
            SQL = " UPDATE ContCadDre" + Chr(13)
            SQL = SQL + " SET " + Chr(13)
            SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + "," + Chr(13)
            SQL = SQL + " Descricao = " + MSqlStr(TxtTitulo.Text) + "," + Chr(13)
            SQL = SQL + " SubTitulo = " + MSqlStr(TxtSubTitulo.Text) + " " + Chr(13)
            SQL = SQL + " WHERE Empresa =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Case VbMsgBoxResult.vbNo
            Ativa_Botao
            Desativa_Campos
            Limpa_Campos
            Opcao = ""
            Exit Sub
        End Select
    End If
End Sub
Private Sub TxtTitulo_GotFocus()
    TxtTitulo.SelStart = 0
    TxtTitulo.SelLength = Len(TxtTitulo)
    TxtTitulo.BackColor = &H80000016
End Sub
Private Sub TxtTitulo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTitulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0: SendKeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTitulo_LostFocus()
    TxtTitulo.BackColor = &H80000005
End Sub
Private Sub Lista_Sequencias()
    DoEvents
    Me.ListaSequencia.Clear
    SQL = "SELECT * FROM ContCadDreSeq " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
    SQL = SQL + " ORDER BY Sequencia,Grau" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then TblCons.MoveFirst
    While Not (TblCons.EOF)
        MsLin = ""
        MsLin = MsLin + "  " + TblCons("Sequencia")
        MsLin = MsLin + "       " + TblCons("Elementar")
        MsLin = MsLin + "     " + TblCons("Grau")
        MsLin = MsLin + "    " + TblCons("Titulo")
        ListaSequencia.AddItem MsLin
        ListaSequencia.Refresh
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub Lista_Faixas()
    DoEvents
    Me.ListaFaixas.Clear
    StrSeq = Mid(lblSequencia2.Caption, 13, 5)
    SQL = "SELECT * FROM ContCadDreItem " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Sequencia = " + MSqlStr(StrSeq) + Chr(13)
    SQL = SQL + " ORDER BY Linha" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then TblCons.MoveFirst
    While Not (TblCons.EOF)
        MsLin = ""
        MsLin = MsLin + " " + TblCons("Linha")
        MsLin = MsLin + Space(6) + Left(Trim(TblCons("Inicial")) + Space(13), 13)
        MsLin = MsLin + Space(4) + TblCons("Final")
        ListaFaixas.AddItem MsLin
        ListaFaixas.Refresh
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub CmdConcluir_Click()
    Limpa_Campos
    Ativa_Botao
    Exit Sub
End Sub
Private Sub CmdExclusao_Click(Index As Integer)
    If Index = 0 Then
    '**********************************************************************************************************************************
    '**************************************************** Exclusão de Faixas **********************************************************
    '**********************************************************************************************************************************
      If ListaFaixas.ListIndex >= 0 Then
        StrSeq = Mid(lblSequencia2.Caption, 13, 5)
        StrLinha = Mid(ListaFaixas.List(ListaFaixas.ListIndex), 3, 5)
        SQL = "DELETE FROM ContCadDreItem " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Sequencia = " + MSqlStr(StrSeq) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Linha = " + MSqlStr(StrLinha) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Lista_Faixas
      End If
    End If
    If Index = 1 Then
    '**********************************************************************************************************************************
    '*************************************************** Exclusão de Sequencia ********************************************************
    '**********************************************************************************************************************************
        If ListaSequencia.ListIndex >= 0 Then
            StrSeq = Mid(lblSequencia2.Caption, 13, 5)
            SQL = "DELETE FROM ContCadDreSeq " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Sequencia = " + MSqlStr(StrSeq) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            Lista_Sequencias
            '**************************************************************************************************************************
            SQL = "DELETE FROM ContCadDreItem " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Sequencia = " + MSqlStr(StrSeq) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            Lista_Faixas
        End If
    End If
End Sub
Private Sub CmdOrdenar_Click(Index As Integer)
    DoEvents
    If Index = 0 Then Lista_Faixas
    If Index = 1 Then Lista_Sequencias
End Sub
Private Sub Gera_Previa()
    Dim iTb As Long, NomTab As String
    NomTab = "ContPlanoSaldo"
    lblAguarde.Visible = True
    lblAguarde.Caption = "Aguarde!! - Processando Saldos..."
    lblAguarde.Refresh
    If Check2.Value = 0 Then NomTab = "ContPlanoSaldo "
    If Check2.Value = 1 Then NomTab = "ContPlanoSaldoTmp "
    '**********************************************************************************************************************
    If Check2.Value = 1 Then CalculaSaldo_Lote
    '**********************************************************************************************************************
    Close 100
    '**********************************************************************************************************************
    Open "C:\LINNER\VIDEO" For Output As #100
    '**********************************************************************************************************************
    DoEvents
    Me.ListaSequencia.Clear
    SQL = "SELECT * FROM ContCadDreSeq " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
    SQL = SQL + " ORDER BY Sequencia,Grau" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then TblCons.MoveFirst
    FraProcessando.Visible = True
    Progress1.Min = 0
    Progress1.Max = TblCons.RecordCount
    Progress1.Value = 0
    While Not (TblCons.EOF)
        DoEvents
        Progress1.Value = Int(Progress1.Value) + 1
        Ntc = 0
        GoSub CalculaFaixa
        If Ntc < 0 Then sDB = "D" Else sDB = "C"
        iTb = Val(TblCons("Grau"))
        Print #100, Tab(iTb); Trim(TblCons("Titulo"));
        Print #100, Tab(85); PFormat(Abs(Ntc), "99999,99#.##"); " "; sDB
        TblCons.MoveNext
    Wend
    Close 100
    '**********************************************************************************************************************
    ListaPrevia.Clear
    Open "C:\LINNER\VIDEO" For Input As #99
    Progress1.Min = 0
    Progress1.Max = TblCons.RecordCount
    Progress1.Value = 0
    While Not EOF(99)
        Line Input #99, WW
        ListaPrevia.AddItem WW
    Wend
    Close 99
    FraProcessando.Visible = False
    Set TblCons = Nothing
    lblAguarde.Caption = ""
    lblAguarde.Refresh
    Exit Sub
    
CalculaFaixa:
    DoEvents
    SQL = "SELECT * FROM ContCadDreItem " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Codigo = " + MSqlStr(TxtCodigo.Text) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Sequencia = " + MSqlStr(TblCons("Sequencia")) + Chr(13)
    Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsSeq.EOF) Then TblConsSeq.MoveFirst
    While Not (TblConsSeq.EOF)
        fINI = TblConsSeq("Inicial")
        fFim = TblConsSeq("Final")
        SQL = "SELECT Sum(SaldoFinal) as Saldo FROM " + NomTab + Chr(13)
        SQL = SQL + " WHERE MesAno = " + MSqlStr(Mid(TblWorkEmp("Data"), 4, 2) + Right(TblWorkEmp("Data"), 2)) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Classificacao >= " + MSqlStr(fINI) + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        SQL = SQL + " Classificacao <= " + MSqlStr(fFim) + Chr(13)
        Set TblConsSaldo = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsSaldo.EOF) Then TblConsSaldo.MoveFirst
        Ntc = Ntc + TblConsSaldo("Saldo")
        TblConsSeq.MoveNext
    Wend
    Set TblConsSeq = Nothing
    Return
End Sub
Private Sub GeraRelatorio()
    DoEvents
    '********************************************************************************************************************************
    SQL = "DROP TABLE " + Usuariooracle + ".ContCadDreRel"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + ".ContCadDreRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Codigo        VARCHAR2(3) ," + Chr(13)
    SQL = SQL + " Descricao     VARCHAR2(100)," + Chr(13)
    SQL = SQL + " SubTitulo     VARCHAR2(100)," + Chr(13)
    SQL = SQL + " Historico     VARCHAR2(110)," + Chr(13)
    SQL = SQL + " Empresa       VARCHAR2(2)," + Chr(13)
    SQL = SQL + " Data          DATE," + Chr(13)
    SQL = SQL + " SaldoFinal    NUMBER(16,2)," + Chr(13)
    SQL = SQL + " Status        VARCHAR2(1)," + Chr(13)
    SQL = SQL + " Linha         VARCHAR2(4)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************************
    DoEvents
    iLinha = 0
    For A = 0 To ListaPrevia.ListCount - 1
        iLinha = iLinha + 1
        sCodigo = TxtCodigo
        sTitulo = TxtTitulo
        sSubTitulo = TxtSubTitulo
        sHistorico = Mid(ListaPrevia.List(A), 1, 80)
        sSaldo = MSqlNum(Mid(ListaPrevia.List(A), 81, 16))
        sStatus = Mid(ListaPrevia.List(A), 98, 1)
        sLinha = Format(CStr(iLinha), "0000")
        '****************************************************************************************************************************
        SQL = " INSERT INTO " + Usuariooracle + ".ContCadDreRel" + Chr(13)
        SQL = SQL + " (Codigo,Descricao,SubTitulo,Historico,Empresa,Data,SaldoFinal,Status,Linha)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " " + MSqlStr(sCodigo) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(sTitulo) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(sSubTitulo) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(sHistorico) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
        SQL = SQL + " " + MSqlNum(sSaldo) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(sStatus) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(sLinha) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Next A
End Sub
Private Sub CalculaSaldo_Lote()
    Dim sUltDia As String
    iAno = Val(Right(TblWorkEmp("Data"), 4))
    iMes = Val(Mid(TblWorkEmp("Data"), 4, 2))
    sUltDia = Day(DateSerial(iAno, iMes + 1, 1) - 1)   ' Ultimo Dia do Mes.
    '****************************************************************************************************************************
    DataInicio = "01" + Right(TblWorkEmp("Data"), 8)
    DataTermino = sUltDia + Right(TblWorkEmp("Data"), 8)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + ".ContPlanoSaldoTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + ".ContPlanoSaldoTmp AS" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Redutor,Empresa,MesAno,Classificacao,Elementar,SaldoInicial,Debito,Credito,SaldoFinal" + Chr(13)
    SQL = SQL + " FROM ContplanoSaldo" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno  = " + MSqlStr(Mid(TblWorkEmp("Data"), 4, 2) + Right(TblWorkEmp("Data"), 2)) + Chr(13)
    SQL = SQL + " AND   Elementar = " + MSqlStr("E")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Debite," + Chr(13)
    SQL = SQL + " Credite," + Chr(13)
    SQL = SQL + " Valor" + Chr(13)
    SQL = SQL + " FROM ContLancamento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Lote = " + MSqlStr("999999") + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(DataInicio, DataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '*******************************************************************************************************************
            SQL = " UPDATE " + Usuariooracle + ".ContPlanoSaldoTmp SET" + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoFinal + " + MSqlNum(TblCons("Valor"))
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons("Debite"))
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
            SQL = " UPDATE " + Usuariooracle + ".ContPlanoSaldoTmp SET" + Chr(13)
            SQL = SQL + " SaldoFinal = SaldoFinal - " + MSqlNum(TblCons("Valor"))
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Redutor = " + MSqlStr(TblCons("Credite"))
            AbreTabela.SqlSELECT (SQL)
            '*******************************************************************************************************************
            Set TblConsAp = Nothing
            '*******************************************************************************************************************
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
