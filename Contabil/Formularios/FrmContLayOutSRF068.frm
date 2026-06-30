VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.ocx"
Begin VB.Form FrmContLayOutSRF068 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Arquivos Magnéticos - SRF068"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11505
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmContLayOutSRF068.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   5580
      Top             =   5910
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
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
      _ExtentY        =   11192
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
      Begin VB.TextBox TxtArqTexto 
         Height          =   315
         Left            =   4290
         TabIndex        =   32
         Top             =   5150
         Width           =   5385
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   750
         Left            =   6700
         Picture         =   "FrmContLayOutSRF068.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   5550
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   750
         Left            =   800
         Picture         =   "FrmContLayOutSRF068.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   5550
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4950
         Left            =   800
         TabIndex        =   1
         Top             =   180
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   8731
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
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   11
            Left            =   200
            TabIndex        =   2
            Top             =   165
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "1.1 - Lançamentos Contábeis"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   12
            Left            =   200
            TabIndex        =   3
            Top             =   450
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "1.2 - Saldos Mensais Contábeis"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   21
            Left            =   200
            TabIndex        =   4
            Top             =   765
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "2.1 - Fornecedores / Clientes"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   31
            Left            =   200
            TabIndex        =   5
            Top             =   1065
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.1 - Mercadorias (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   32
            Left            =   200
            TabIndex        =   6
            Top             =   1365
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.2 - Dados Transportes (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   33
            Left            =   200
            TabIndex        =   7
            Top             =   1665
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.3 - Itens de Mercadorias (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   34
            Left            =   200
            TabIndex        =   8
            Top             =   1965
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.4 - Serviços (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   36
            Left            =   200
            TabIndex        =   10
            Top             =   2565
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.6 - Transporte (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   37
            Left            =   200
            TabIndex        =   11
            Top             =   2865
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.7 - Itens de Transportes (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   38
            Left            =   200
            TabIndex        =   12
            Top             =   3165
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.8 - Nota Simplificada (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   39
            Left            =   200
            TabIndex        =   13
            Top             =   3465
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.9 - Itens de Nota Simplificada (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   310
            Left            =   200
            TabIndex        =   14
            Top             =   3765
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.10 - Mecadorias (Entradas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   311
            Left            =   200
            TabIndex        =   15
            Top             =   4065
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.11 - Itens de Mercadorias (Entradas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   312
            Left            =   200
            TabIndex        =   16
            Top             =   4365
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.12 - Serviços (Entradas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   313
            Left            =   200
            TabIndex        =   17
            Top             =   4650
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.13 - Itens de Serviços (Entradas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   41
            Left            =   5100
            TabIndex        =   18
            Top             =   495
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "4.1 - Controle de Estoques (Inventário)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   35
            Left            =   200
            TabIndex        =   9
            Top             =   2265
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7056
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "3.5 - Itens de Serviços (Saídas)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   42
            Left            =   5100
            TabIndex        =   19
            Top             =   795
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "4.2 - Registro de Inventário (Inventário)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   51
            Left            =   5100
            TabIndex        =   20
            Top             =   1095
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "5.1 - Produtos"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   52
            Left            =   5100
            TabIndex        =   21
            Top             =   1395
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "5.2 - Insumos Relacionados"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   53
            Left            =   5100
            TabIndex        =   22
            Top             =   1695
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "5.3 - Embalagens Relacionadas"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   62
            Left            =   5100
            TabIndex        =   24
            Top             =   2295
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "6.2 - Saldos de Depreciação (Patrimonio)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   72
            Left            =   5100
            TabIndex        =   27
            Top             =   3195
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "7.2- Cadastro de Empregados"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   61
            Left            =   5100
            TabIndex        =   23
            Top             =   1995
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "6.1- Saldos de Correção Monetária (Patrimonio)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   71
            Left            =   5100
            TabIndex        =   26
            Top             =   2895
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "7.1- Folha de Pagamento"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   63
            Left            =   5100
            TabIndex        =   25
            Top             =   2595
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "6.3 - Cadastro de Bens (Patrimonio)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   82
            Left            =   5100
            TabIndex        =   29
            Top             =   3795
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "8.2 - Códigos e Estruturas"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   81
            Left            =   5100
            TabIndex        =   28
            Top             =   3495
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "8.1- Pessoas Físicas e Juridicas Relacionadas"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   83
            Left            =   5100
            TabIndex        =   30
            Top             =   4095
            Width           =   4005
            _Version        =   65536
            _ExtentX        =   7064
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "8.3 - Códigos Relacionados"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin VB.Label LblArqTexto 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo  :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2100
         TabIndex        =   31
         Top             =   5150
         Width           =   2130
      End
   End
End
Attribute VB_Name = "FrmContLayOutSRF068"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtArqTexto = "F:\SRF068"
End Sub
Private Sub TxtArqTexto_GotFocus()
    TxtArqTexto.SelStart = 0
    TxtArqTexto.SelLength = Len(TxtArqTexto)
    TxtArqTexto.BackColor = &H80000016
End Sub
Private Sub TxtArqTexto_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtArqTexto_LostFocus()
    TxtArqTexto.BackColor = &H80000005
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub

