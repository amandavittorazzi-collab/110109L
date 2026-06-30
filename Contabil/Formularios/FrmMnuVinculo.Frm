VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmMnuVinculo 
   Caption         =   "Cadastro de Vinculos por Programas"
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
   Icon            =   "FrmMnuVinculo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.CommandButton CmdUsuario 
      Height          =   400
      Left            =   4584
      Picture         =   "FrmMnuVinculo.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Vincular por Usuário"
      Top             =   50
      Width           =   2290
   End
   Begin VB.CommandButton CmdSair 
      Height          =   400
      Left            =   9168
      Picture         =   "FrmMnuVinculo.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Sair"
      Top             =   50
      Width           =   2290
   End
   Begin VB.CommandButton CmdListar 
      Height          =   400
      Left            =   6876
      Picture         =   "FrmMnuVinculo.frx":075E
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Listar"
      Top             =   50
      Width           =   2290
   End
   Begin VB.CommandButton CmdAltera 
      Height          =   400
      Left            =   0
      Picture         =   "FrmMnuVinculo.frx":0BA0
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Alterar"
      Top             =   50
      Width           =   2290
   End
   Begin VB.CommandButton CmdDuplica 
      Height          =   400
      Left            =   2292
      Picture         =   "FrmMnuVinculo.frx":0CEA
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Duplicar"
      Top             =   50
      Width           =   2290
   End
   Begin Threed.SSFrame SSFrame4 
      Height          =   5925
      Left            =   0
      TabIndex        =   5
      Top             =   360
      Width           =   11385
      _Version        =   65536
      _ExtentX        =   20082
      _ExtentY        =   10451
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraUsuario 
         Height          =   5475
         Left            =   11490
         TabIndex        =   68
         Top             =   3870
         Width           =   11235
         Begin VB.ListBox ListaUsuarioProgramaOk 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1215
            Left            =   5820
            Sorted          =   -1  'True
            TabIndex        =   77
            Top             =   2820
            Width           =   4750
         End
         Begin VB.ListBox ListaUsuarioVinculo 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2700
            Left            =   500
            Sorted          =   -1  'True
            TabIndex        =   72
            Top             =   1260
            Width           =   4750
         End
         Begin VB.ListBox ListaUsuarioPrograma 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1215
            Left            =   5800
            Sorted          =   -1  'True
            TabIndex        =   71
            Top             =   1260
            Width           =   4750
         End
         Begin VB.CommandButton CmdUsuOk 
            Caption         =   "&Ok"
            Height          =   615
            Left            =   480
            TabIndex        =   70
            Top             =   4620
            Width           =   4750
         End
         Begin VB.CommandButton CmdUsuCancel 
            Caption         =   "&Cancelar"
            Height          =   615
            Left            =   5800
            TabIndex        =   69
            Top             =   4620
            Width           =   4750
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H0000C000&
            Caption         =   "PROGRAMAS VINCULADOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   5820
            TabIndex        =   78
            Top             =   2580
            Width           =   4755
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            Caption         =   "USUÁRIOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   500
            TabIndex        =   76
            Top             =   1020
            Width           =   4750
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H00FF0000&
            Caption         =   "PROGRAMAS A VINCULAR"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   5800
            TabIndex        =   75
            Top             =   1020
            Width           =   4750
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H00FF00FF&
            Caption         =   "MANUTENÇÃO VÍNCULOS POR USUÁRIO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1560
            TabIndex        =   74
            Top             =   360
            Width           =   8415
         End
         Begin VB.Label LblDispUsu 
            Alignment       =   2  'Center
            BackColor       =   &H00C00000&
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
            ForeColor       =   &H00FFFFFF&
            Height          =   375
            Left            =   495
            TabIndex        =   73
            Top             =   4140
            Width           =   10095
         End
      End
      Begin VB.Frame FraDuplica 
         Height          =   5475
         Left            =   11190
         TabIndex        =   59
         Top             =   2100
         Width           =   11235
         Begin VB.CommandButton CmdCancela 
            Caption         =   "&Cancelar"
            Height          =   615
            Left            =   5800
            TabIndex        =   65
            Top             =   4620
            Width           =   4750
         End
         Begin VB.CommandButton CmdOk 
            Caption         =   "&Ok"
            Height          =   615
            Left            =   480
            TabIndex        =   64
            Top             =   4620
            Width           =   4750
         End
         Begin VB.ListBox ListaDestino 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2700
            Left            =   5800
            Sorted          =   -1  'True
            TabIndex        =   63
            Top             =   1260
            Width           =   4750
         End
         Begin VB.ListBox ListaOrigem 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2700
            Left            =   500
            Sorted          =   -1  'True
            TabIndex        =   61
            Top             =   1260
            Width           =   4750
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00C00000&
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
            ForeColor       =   &H00FFFFFF&
            Height          =   375
            Left            =   495
            TabIndex        =   67
            Top             =   4140
            Width           =   10095
         End
         Begin VB.Label Label6 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            Caption         =   "DUPLICAR VÍNCULOS DE UM USUÁRIO PARA OUTRO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1560
            TabIndex        =   66
            Top             =   360
            Width           =   8415
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H0000C000&
            Caption         =   "USUÁRIOS DESTINO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   5800
            TabIndex        =   62
            Top             =   1020
            Width           =   4750
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            Caption         =   "USUÁRIOS ORIGEM"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   500
            TabIndex        =   60
            Top             =   1020
            Width           =   4750
         End
      End
      Begin VB.Frame FraVinculo 
         Height          =   5655
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   11205
         Begin VB.CommandButton CmdClassificar 
            Height          =   350
            Left            =   6660
            Picture         =   "FrmMnuVinculo.frx":1B2C
            Style           =   1  'Graphical
            TabIndex        =   82
            ToolTipText     =   "Classificar"
            Top             =   1550
            Width           =   4500
         End
         Begin VB.CommandButton CmdExcluir 
            Height          =   350
            Left            =   2070
            Picture         =   "FrmMnuVinculo.frx":20B6
            Style           =   1  'Graphical
            TabIndex        =   81
            ToolTipText     =   "Excluir o Programa e Vínculos"
            Top             =   1550
            Width           =   4500
         End
         Begin VB.ListBox ListaPrograma 
            BackColor       =   &H00FFFBF2&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   1215
            ItemData        =   "FrmMnuVinculo.frx":2200
            Left            =   2055
            List            =   "FrmMnuVinculo.frx":2207
            TabIndex        =   10
            Top             =   330
            Width           =   9105
         End
         Begin VB.ListBox ListaSistema 
            BackColor       =   &H00F4FFFF&
            ForeColor       =   &H00000000&
            Height          =   1530
            ItemData        =   "FrmMnuVinculo.frx":221A
            Left            =   50
            List            =   "FrmMnuVinculo.frx":2221
            Sorted          =   -1  'True
            TabIndex        =   8
            ToolTipText     =   "Tecle [DEL] para Excluir o Sistema"
            Top             =   350
            Width           =   2000
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   3
            Left            =   7065
            TabIndex        =   41
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   7
            Left            =   7965
            TabIndex        =   45
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   8
            Left            =   8190
            TabIndex        =   46
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   9
            Left            =   8415
            TabIndex        =   47
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   10
            Left            =   8640
            TabIndex        =   48
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   11
            Left            =   8865
            TabIndex        =   49
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   12
            Left            =   9090
            TabIndex        =   50
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   13
            Left            =   9315
            TabIndex        =   51
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   14
            Left            =   9540
            TabIndex        =   52
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   15
            Left            =   9765
            TabIndex        =   53
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   16
            Left            =   9990
            TabIndex        =   54
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   17
            Left            =   10215
            TabIndex        =   55
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   18
            Left            =   10440
            TabIndex        =   56
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   19
            Left            =   10665
            TabIndex        =   57
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   20
            Left            =   10890
            TabIndex        =   58
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   2
            Left            =   6840
            TabIndex        =   40
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   4
            Left            =   7290
            TabIndex        =   42
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   6
            Left            =   7740
            TabIndex        =   44
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   5
            Left            =   7515
            TabIndex        =   43
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtPasta 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   1
            Left            =   6615
            TabIndex        =   39
            Top             =   5210
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   1
            Left            =   6615
            TabIndex        =   17
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   5
            Left            =   7515
            TabIndex        =   21
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   6
            Left            =   7740
            TabIndex        =   22
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   4
            Left            =   7290
            TabIndex        =   20
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   2
            Left            =   6840
            TabIndex        =   18
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   20
            Left            =   10890
            TabIndex        =   36
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   19
            Left            =   10665
            TabIndex        =   35
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   18
            Left            =   10440
            TabIndex        =   34
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   17
            Left            =   10215
            TabIndex        =   33
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   16
            Left            =   9990
            TabIndex        =   32
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   15
            Left            =   9765
            TabIndex        =   31
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   14
            Left            =   9540
            TabIndex        =   30
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   13
            Left            =   9315
            TabIndex        =   29
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   12
            Left            =   9090
            TabIndex        =   28
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   11
            Left            =   8865
            TabIndex        =   27
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   10
            Left            =   8640
            TabIndex        =   26
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   9
            Left            =   8415
            TabIndex        =   24
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   8
            Left            =   8190
            TabIndex        =   25
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   7
            Left            =   7965
            TabIndex        =   23
            Top             =   4800
            Width           =   220
         End
         Begin VB.TextBox TxtBotao 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Index           =   3
            Left            =   7065
            TabIndex        =   19
            Top             =   4800
            Width           =   220
         End
         Begin VB.ListBox ListaUsuario 
            BackColor       =   &H00FAF4FF&
            ForeColor       =   &H000000FF&
            Height          =   3420
            Left            =   30
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   2110
            Width           =   5500
         End
         Begin VB.ListBox ListaAtivo 
            BackColor       =   &H00F5FFF0&
            ForeColor       =   &H00008000&
            Height          =   2370
            Left            =   5550
            Sorted          =   -1  'True
            TabIndex        =   14
            Top             =   2115
            Width           =   5600
         End
         Begin VB.Label LblPastaTitulo 
            Alignment       =   1  'Right Justify
            Caption         =   "PASTAS : "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Left            =   5550
            TabIndex        =   37
            Top             =   5050
            Width           =   1050
         End
         Begin VB.Label LblPasta 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   " 01 02 03 04 05 06 07 08 09 10 11 12 13 14 15 16 17 18 19 20 "
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000040&
            Height          =   180
            Left            =   6570
            TabIndex        =   38
            Top             =   5050
            Width           =   4575
         End
         Begin VB.Label LblBotaoTitulo 
            Alignment       =   1  'Right Justify
            Caption         =   "BOTÕES:  "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   450
            Left            =   5550
            TabIndex        =   15
            Top             =   4650
            Width           =   1050
         End
         Begin VB.Label LblBotao 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   " 01 02 03 04 05 06 07 08 09 10 11 12 13 14 15 16 17 18 19 20 "
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000040&
            Height          =   180
            Left            =   6555
            TabIndex        =   16
            Top             =   4650
            Width           =   4590
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            Caption         =   "Para ativar e desativar [DuploClick] "
            ForeColor       =   &H00400040&
            Height          =   210
            Left            =   5550
            TabIndex        =   79
            Top             =   4470
            Width           =   5600
         End
         Begin VB.Label Label12 
            Height          =   1050
            Left            =   5550
            TabIndex        =   80
            Top             =   4450
            Width           =   5600
         End
         Begin VB.Label LblPrograma 
            Alignment       =   2  'Center
            BackColor       =   &H00FF0000&
            Caption         =   "PROGRAMAS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   200
            Left            =   2050
            TabIndex        =   9
            Top             =   150
            Width           =   9100
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H0000FFFF&
            Caption         =   "SISTEMAS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   200
            Left            =   50
            TabIndex        =   7
            Top             =   150
            Width           =   2000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            Caption         =   "USUÁRIOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   200
            Left            =   45
            TabIndex        =   11
            Top             =   1900
            Width           =   5500
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H0000C000&
            Caption         =   "USUÁRIOS ATIVOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   200
            Left            =   5550
            TabIndex        =   13
            Top             =   1900
            Width           =   5600
         End
      End
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   120
      Top             =   600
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
End
Attribute VB_Name = "FrmMnuVinculo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblVinculo As Recordset
Dim SQLVinculo As String
Dim Sistema As String
Dim Programa As String
Dim Usuario As String
Dim Idx As Integer
Dim Ver As String
Dim IdxList As Integer
Dim Origem As String
Dim Destino As String
Dim UsuarioLista As String
Dim Classificar As Boolean
Dim SistemaAux As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    SQLVinculo = "SELECT * FROM MnuVinculo"
    Set TblVinculo = AbreTabela.SqlSELECT(SQLVinculo)
    ListaAtivo.Height = 3420
    IdxList = 0
    FraVinculo.Left = 100
    FraVinculo.Top = 250
    FraDuplica.Visible = False
    FraDuplica.Left = 100
    FraDuplica.Top = 250
    FraUsuario.Visible = False
    FraUsuario.Left = 100
    FraUsuario.Top = 250
    ListaSistema.Clear
    ListaPrograma.Clear
    ListaUsuario.Clear
    ListaAtivo.Clear
    LblBotao.Visible = False
    LblBotaoTitulo.Visible = False
    ListaAtivo.Height = 3420
    For A = 1 To 20
        TxtBotao(A) = ""
        TxtBotao(A).Visible = False
    Next A
    LblPasta.Visible = False
    LblPastaTitulo.Visible = False
    For A = 1 To 20
        TxtPasta(A) = ""
        TxtPasta(A).Visible = False
    Next A
    Classificar = False
    Me.Show
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Vinculos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Vinculos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub CmdAltera_Click()
    FraVinculo.Visible = True
    FraDuplica.Visible = False
    FraUsuario.Visible = False
    CarregarDbas
    CarregarSistema
End Sub
Private Sub CmdDuplica_Click()
    FraVinculo.Visible = False
    FraDuplica.Visible = True
    FraUsuario.Visible = False
    Origem = ""
    Destino = ""
    LblDisp = ""
    Duplicar
End Sub
Private Sub CmdUsuario_Click()
    FraVinculo.Visible = False
    FraDuplica.Visible = False
    FraUsuario.Visible = True
    Origem = ""
    Destino = ""
    LblDisp = ""
    CarregaUsuario
End Sub
Private Sub CarregaUsuario()
    ListaUsuarioVinculo.Clear
    SQL = "SELECT Usuario FROM MnuUsuario ORDER BY Usuario"
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    TblUsuario.MoveFirst
    While Not (TblUsuario.EOF)
        ListaUsuarioVinculo.AddItem (TblUsuario("Usuario"))
        TblUsuario.MoveNext
    Wend
    Set TblUsuario = Nothing
End Sub
Private Sub CmdListar_Click()
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "MnuVinculo.rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Vínculos de Usuarios"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdSair_Click()
    Unload Me
End Sub
Private Sub Duplicar()
    Origem = ""
    Destino = ""
    LblDisp = ""
    ListaOrigem.Clear
    ListaDestino.Clear
    SQL = "SELECT Usuario FROM MnuUsuario ORDER BY Usuario"
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    TblUsuario.MoveFirst
    While Not (TblUsuario.EOF)
        ListaOrigem.AddItem (TblUsuario("Usuario"))
        ListaDestino.AddItem (TblUsuario("Usuario"))
        TblUsuario.MoveNext
    Wend
    Set TblUsuario = Nothing
End Sub
Private Sub CmdOk_Click()
    If Origem <> "" And Destino <> "" Then
        SQL = "DELETE FROM MnuVinculo WHERE Usuario =" + AspTip + Destino + AspTip
        AbreTabela.SqlSELECT (SQL)
        SQL = "INSERT INTO MnuVinculo "
        SQL = SQL + " SELECT Programa,Botao," + AspTip + Destino + AspTip + ",BotaoAcesso,PastaAcesso "
        SQL = SQL + " FROM MnuVinculo  WHERE Usuario =" + AspTip + Origem + AspTip
        AbreTabela.SqlSELECT (SQL)
        MsgBox "Duplicado com  Sucesso !!!", vbInformation, "Atenção ! ! !"
    End If
End Sub
Private Sub CmdCancela_Click()
    FraVinculo.Visible = True
    FraDuplica.Visible = False
End Sub
Private Sub ListaOrigem_Click()
    Origem = ListaOrigem
    If Origem = Destino Then
        MsgBox "Não Pode ser o Mesmo", vbExclamation, "Atenção ! ! !"
        Origem = ""
    End If
    If Origem <> "" And Destino <> "" Then
        LblDisp = "Copiar Vínculos de   " + Origem + "   para    " + Destino
    End If
End Sub
Private Sub ListaDestino_Click()
    Destino = ListaDestino
    If Origem = Destino Then
        MsgBox "Não Pode ser o Mesmo", vbExclamation, "Atenção ! ! !"
        Destino = ""
    End If
    If Origem <> "" And Destino <> "" Then
        LblDisp = "Copiar Vínculos de   " + Origem + "   para    " + Destino
    End If
End Sub
Private Sub ListaSistema_KeyDown(KeyCode As Integer, Shift As Integer)
    Sistema = Trim(Left(ListaSistema + " ", InStr(ListaSistema + " ", " ")))
    SistemaAux = ""
    If Sistema = "AGRICOLA" Then SistemaAux = "AGR"
    If Sistema = "ARQUIVO" Then SistemaAux = "ARQ"
    If Sistema = "CADASTRO" Then SistemaAux = "CAD"
    If Sistema = "CADASTROPADRAO" Then SistemaAux = "CAB"
    If Sistema = "CARTAO" Then SistemaAux = "CCC"
    If Sistema = "CARTEIRA" Then SistemaAux = "CART"
    If Sistema = "CAF" Then SistemaAux = "CAF"
    If Sistema = "CDM" Then SistemaAux = "CDM"
    If Sistema = "CEP" Then SistemaAux = "CEP"
    If Sistema = "CCORRENTE" Then SistemaAux = "CCORRENTE"
    If Sistema = "COBRANCA" Then SistemaAux = "COB"
    If Sistema = "CONTABIL" Then SistemaAux = "CONT"
    If Sistema = "COMBUSTIVEL" Then SistemaAux = "COMB"
    If Sistema = "CROSSDOCK" Then SistemaAux = "CROSS"
    If Sistema = "ESTOQUE" Then SistemaAux = "EST"
    If Sistema = "FINANCEIRO" Then SistemaAux = "FIN"
    If Sistema = "FOLHA" Then SistemaAux = "FPG"
    If Sistema = "GERENCIAL" Then SistemaAux = "GER"
    If Sistema = "LIVRO" Then SistemaAux = "LIV"
    If Sistema = "MENU" Then SistemaAux = "MNU"
    If Sistema = "PAGAR" Then SistemaAux = "CAP"
    If Sistema = "RECEBER" Then SistemaAux = "REC"
    If Sistema = "TRANSPORTADOR" Then SistemaAux = "TRANSP"
    If Sistema = "VAREJO" Then SistemaAux = "VAR"
    If Sistema = "VENDAORC" Then SistemaAux = "VENDA"
    If Sistema = "VENDAVAREJO" Then SistemaAux = "VENDA"
    If Sistema = "STORE" Then SistemaAux = "LJ"
    If Sistema = "STOREPRO" Then SistemaAux = "LJ"
    '****************************************************************************************************************************
    If KeyCode = 46 Then
        MsgOk = MsgBox("Deseja realmente excluir o Sistema : " + Sistema + " ?", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If MsgOk = vbYes Then
            '********************************************************************************************************************
            SQL = "DELETE FROM MnuVinculo WHERE Programa =" + AspTip + "*" + Sistema + AspTip
            SQL = SQL + " OR Programa =" + AspTip + "*" + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuPrograma WHERE Codigo=" + AspTip + "*" + Sistema + AspTip
            SQL = SQL + " OR Codigo =" + AspTip + "*" + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuPasta WHERE Programa=" + AspTip + "*" + Sistema + AspTip
            SQL = SQL + " OR Programa =" + AspTip + "*" + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuBotao WHERE Programa=" + AspTip + "*" + Sistema + AspTip
            SQL = SQL + " OR Programa =" + AspTip + "*" + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuVinculo WHERE LPAD(Programa," + CStr(Len(Sistema)) + ") =" + AspTip + Sistema + AspTip
            If SistemaAux <> "" Then SQL = SQL + " OR LPAD(Programa," + CStr(Len(SistemaAux)) + ") =" + AspTip + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuPrograma WHERE LPAD(Codigo," + CStr(Len(Sistema)) + ") =" + AspTip + Sistema + AspTip
            If SistemaAux <> "" Then SQL = SQL + " OR LPAD(Codigo," + CStr(Len(SistemaAux)) + ") =" + AspTip + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuPasta WHERE LPAD(Programa," + CStr(Len(Sistema)) + ") =" + AspTip + Sistema + AspTip
            If SistemaAux <> "" Then SQL = SQL + " OR LPAD(Programa," + CStr(Len(SistemaAux)) + ") =" + AspTip + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            SQL = "DELETE FROM MnuBotao WHERE LPAD(Programa," + CStr(Len(Sistema)) + ") =" + AspTip + Sistema + AspTip
            If SistemaAux <> "" Then SQL = SQL + " OR LPAD(Programa," + CStr(Len(SistemaAux)) + ") =" + AspTip + SistemaAux + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            CarregarSistema
            ListaPrograma.Clear
            ListaUsuario.Clear
            ListaAtivo.Clear
            LblBotao.Visible = False
            LblBotaoTitulo.Visible = False
            ListaAtivo.Height = 3420
            For A = 1 To 20
                TxtBotao(A) = ""
                TxtPasta(A) = ""
                TxtBotao(A).Visible = False
                TxtPasta(A).Visible = False
            Next A
        End If
    End If
End Sub
Private Sub ListaSistema_Click()
    ListaPrograma.Clear
    ListaUsuario.Clear
    ListaAtivo.Clear
    LblBotao.Visible = False
    LblBotaoTitulo.Visible = False
    ListaAtivo.Height = 3420
    For A = 1 To 20
        TxtBotao(A) = ""
        TxtPasta(A) = ""
        TxtBotao(A).Visible = False
        TxtPasta(A).Visible = False
    Next A
    Sistema = Trim(Left(ListaSistema + " ", InStr(ListaSistema + " ", " ")))
    Carregar
    ListaSistema.SetFocus
End Sub
Private Sub ListaPrograma_Click()
     For A = 1 To 20
        TxtBotao(A) = ""
        TxtPasta(A) = ""
    Next A
    Programa = Trim(Left(ListaPrograma + " ", InStr(ListaPrograma + " ", " ")))
    If Left(Programa, 3) <> "---" Then
        Vincular
    Else
        ListaAtivo.Clear
        ListaUsuario.Clear
    End If
End Sub
Private Sub ListaAtivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        ListaAtivo_DblClick
        ListaAtivo_Click
    End If
End Sub
Private Sub ListaAtivo_Click()
    If ListaAtivo = "" Then Exit Sub
    SQL = "SELECT Usuario FROM MnuUsuario WHERE Nome = " + AspTip + ListaAtivo + AspTip
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    Usuario = TblUsuario("Usuario")
    Set TblUsuario = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + Programa + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + AspTip + Usuario + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCons("BotaoAcesso"))) Then
        For A = 1 To 20
            TxtBotao(A) = Mid(TblCons("BotaoAcesso"), A, 1)
            TxtBotao(A).Enabled = True
        Next A
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = "SELECT PastaAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + Programa + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + AspTip + Usuario + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To 20
        TxtPasta(A) = ""
        TxtPasta(A).Enabled = True
    Next A
    If Not (IsNull(TblCons("PastaAcesso"))) Then
        For A = 1 To 20
            TxtPasta(A) = Mid(TblCons("PastaAcesso"), A, 1)
        Next A
        Set TblCons = Nothing
    End If
End Sub
Private Sub ListaAtivo_DblClick()
    SQL = "DELETE FROM MnuVinculo WHERE MnuVinculo.Usuario = " + AspTip + Usuario + AspTip + " AND  MnuVinculo.Programa = " + AspTip + Programa + AspTip
    Set TblVinculo = AbreTabela.SqlSELECT(SQL)
    Set TblVinculo = Nothing
    For A = 1 To 20
        TxtBotao(A) = " "
        TxtPasta(A) = " "
    Next A
    ListaPosicao = ListaAtivo.ListIndex
    Vincular
    If ListaPosicao >= ListaAtivo.ListCount Then ListaPosicao = ListaAtivo.ListCount - 1
    ListaAtivo.ListIndex = ListaPosicao
    If ListaAtivo.ListCount <> 0 Then
        ListaAtivo.SetFocus
        ListaAtivo_Click
    Else
        ListaUsuario.SetFocus
        ListaUsuario_Click
    End If
End Sub
Private Sub ListaUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        ListaUsuario_DblClick
        ListaUsuario_Click
    End If
End Sub
Private Sub ListaUsuario_Click()
    For A = 1 To 20
        TxtBotao(A) = ""
    Next A
    For A = 1 To 20
        TxtPasta(A) = ""
    Next A
    '****************************************************************************************************************************
    If ListaUsuario = "" Then Exit Sub
    SQL = "SELECT * FROM MnuUsuario WHERE Nome = " + AspTip + ListaUsuario + AspTip
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    Usuario = TblUsuario("Usuario")
    Set TblUsuario = Nothing
End Sub
Private Sub ListaUsuario_DblClick()
    SQL = "INSERT INTO MnuVinculo(Usuario, Programa, Botao,BotaoAcesso)"
    SQL = SQL + " VALUES( "
    SQL = SQL + AspTip + Usuario + AspTip + ", "
    SQL = SQL + AspTip + Programa + AspTip + ", "
    SQL = SQL + AspTip + "X" + AspTip + ","
    SQL = SQL + AspTip + Space(20) + AspTip + ")"
    AbreTabela.SqlSELECT (SQL)
    ListaPosicao = ListaUsuario.ListIndex
    Vincular
    If ListaPosicao >= ListaUsuario.ListCount Then ListaPosicao = ListaUsuario.ListCount - 1
    ListaUsuario.ListIndex = ListaPosicao
    If ListaUsuario.ListCount <> 0 Then
        ListaUsuario.SetFocus
        ListaUsuario_Click
    Else
        ListaAtivo.SetFocus
        ListaAtivo_Click
    End If
End Sub
Private Sub Vincular()
    ListaUsuario.Clear
    ListaAtivo.Clear
    '****************************************************************************************************************************
    ListaUsuarioOk = 0
    ListaAtivoOk = 0
    '****************************************************************************************************************************
    SQL = "SELECT MnuUsuario.Nome AS Nome " + Chr(13)
    SQL = SQL + " FROM  MnuUsuario " + Chr(13)
    SQL = SQL + " MINUS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " MnuUsuario.Nome AS Nome " + Chr(13)
    SQL = SQL + " FROM  MnuVinculo,MnuUsuario " + Chr(13)
    SQL = SQL + " WHERE MnuVinculo.Usuario = MnuUsuario.Usuario " + Chr(13)
    SQL = SQL + " AND   MnuVinculo.Programa = " + AspTip + Programa + AspTip + Chr(13)
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    If Not (TblUsuario.EOF) Then
        TblUsuario.MoveFirst
        While Not (TblUsuario.EOF)
            ListaUsuario.AddItem (TblUsuario("Nome"))
            ListaUsuarioOk = 1
            TblUsuario.MoveNext
        Wend
    End If
    Set TblUsuario = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT "
    SQL = SQL + " MnuUsuario.Nome AS Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " MnuVinculo,MnuUsuario " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " MnuVinculo.Usuario=MnuUsuario.Usuario " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " MnuVinculo.Programa = " + AspTip + Programa + AspTip
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
    If Not (TblUsuario.EOF) Then
        TblUsuario.MoveFirst
        While Not (TblUsuario.EOF)
            ListaAtivo.AddItem (TblUsuario("Nome"))
            ListaAtivoOk = 1
            TblUsuario.MoveNext
        Wend
    End If
    Set TblUsuario = Nothing
    If ListaUsuarioOk = 1 Then
        ListaUsuario.SetFocus
    Else
        ListaAtivo.SetFocus
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    For A = 1 To 20
        SQL = "SELECT Nome FROM MnuBotao" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + Programa + AspTip + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        MascTip = "##": MascCpo = A: Mascara
        SQL = SQL + " Botao = " + AspTip + MascRet + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If A = 1 Then LblBotao.Visible = True: LblBotaoTitulo.Visible = True: ListaAtivo.Height = 2370: DoEvents
            TxtBotao(A).Visible = True
            TxtBotao(A).ToolTipText = TblCons("Nome")
            TxtBotao(A).Enabled = False
        Else
            If A = 1 Then LblBotao.Visible = False: LblBotaoTitulo.Visible = False: ListaAtivo.Height = 3420: DoEvents
            TxtBotao(A) = ""
            TxtBotao(A).ToolTipText = ""
            TxtBotao(A).Visible = False
        End If
        Set TblCons = Nothing
    Next A
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    For A = 1 To 20
        SQL = "SELECT Nome FROM MnuPasta" + Chr(13)
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + Programa + AspTip + Chr(13)
        SQL = SQL + " AND " + Chr(13)
        MascTip = "##": MascCpo = A: Mascara
        SQL = SQL + " Pasta = " + AspTip + MascRet + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If A = 1 Then LblPasta.Visible = True: LblPastaTitulo.Visible = True
            TxtPasta(A).Visible = True
            TxtPasta(A).ToolTipText = TblCons("Nome")
            TxtPasta(A).Enabled = False
        Else
            If A = 1 Then LblPasta.Visible = False: LblPastaTitulo.Visible = False
            TxtPasta(A) = ""
            TxtPasta(A).ToolTipText = ""
            TxtPasta(A).Visible = False
        End If
        Set TblCons = Nothing
    Next A
End Sub
Private Sub CarregarSistema()
    SQL = "SELECT * FROM MnuPrograma WHERE SUBSTR(Codigo,1,1)= '*' ORDER BY Codigo"
    Set TblPrograma = AbreTabela.SqlSELECT(SQL)
    ListaSistema.Clear
    On Error Resume Next
    TblPrograma.MoveFirst
    While Not (TblPrograma.EOF)
        If Left(TblPrograma("Codigo"), 1) = "*" Then
            Ms = Mid(TblPrograma("Codigo"), 2)
            ListaSistema.AddItem (Ms)
        End If
        TblPrograma.MoveNext
    Wend
    Set TblPrograma = Nothing
    ListaSistema.SetFocus
    Classificar = True
End Sub
Private Sub Carregar()
    IdxList = 0
    If Sistema = "AGRICOLA" Then SistemaAux = "AGR"
    If Sistema = "ARQUIVO" Then SistemaAux = "ARQ"
    If Sistema = "CADASTRO" Then SistemaAux = "CAD"
    If Sistema = "CADASTROPADRAO" Then SistemaAux = "CAB"
    If Sistema = "CARTAO" Then SistemaAux = "CCC"
    If Sistema = "CARTEIRA" Then SistemaAux = "CART"
    If Sistema = "CAF" Then SistemaAux = "CAF"
    If Sistema = "CDM" Then SistemaAux = "CDM"
    If Sistema = "CEP" Then SistemaAux = "CEP"
    If Sistema = "CCORRENTE" Then SistemaAux = "CCORRENTE"
    If Sistema = "COBRANCA" Then SistemaAux = "COB"
    If Sistema = "CONTABIL" Then SistemaAux = "CONT"
    If Sistema = "COMBUSTIVEL" Then SistemaAux = "COMB"
    If Sistema = "CROSSDOCK" Then SistemaAux = "CROSS"
    If Sistema = "ESTOQUE" Then SistemaAux = "EST"
    If Sistema = "FINANCEIRO" Then SistemaAux = "FIN"
    If Sistema = "FOLHA" Then SistemaAux = "FPG"
    If Sistema = "GERENCIAL" Then SistemaAux = "GER"
    If Sistema = "LIVRO" Then SistemaAux = "LIV"
    If Sistema = "MENU" Then SistemaAux = "MNU"
    If Sistema = "PAGAR" Then SistemaAux = "CAP"
    If Sistema = "RECEBER" Then SistemaAux = "REC"
    If Sistema = "TRANSPORTADOR" Then SistemaAux = "TRANSP"
    If Sistema = "VAREJO" Then SistemaAux = "VAR"
    If Sistema = "VENDAORC" Then SistemaAux = "VENDA"
    If Sistema = "VENDAVAREJO" Then SistemaAux = "VENDA"
    If Sistema = "STORE" Then SistemaAux = "LJ"
    If Sistema = "STOREPRO" Then SistemaAux = "LJ"
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuPrograma "
    SQL = SQL + " WHERE "
    SQL = SQL + " Codigo = " + AspTip + "*" + Sistema + AspTip
    SQL = SQL + " OR "
    SQL = SQL + " LPAD(Codigo," + CStr(Len(Sistema)) + ") = " + AspTip + Sistema + AspTip
    SQL = SQL + " OR "
    SQL = SQL + " LPAD(Codigo," + CStr(Len(SistemaAux)) + ") = " + AspTip + SistemaAux + AspTip
    SQL = SQL + " ORDER BY Codigo"
    Set TblPrograma = AbreTabela.SqlSELECT(SQL)
    ListaPrograma.Clear
    On Error Resume Next
    TblPrograma.MoveFirst
    While Not (TblPrograma.EOF)
        Ms = Left(TblPrograma("Codigo") + Space(25), 25)
        If Trim(TblPrograma("Codigo")) <> Trim(TblPrograma("Nome")) Then
            Ms = Ms + " [" + Trim(TblPrograma("Nome")) + "]"
        End If
        ListaPrograma.AddItem (Ms)
        TblPrograma.MoveNext
    Wend
    Set TblPrograma = Nothing
    ListaPrograma.SetFocus
End Sub
Private Sub TxtBotao_GotFocus(Index As Integer)
    TxtBotao(Index).SelStart = 0
    TxtBotao(Index).SelLength = Len(TxtBotao(Index))
    TxtBotao(Index).BackColor = &H80000016
End Sub
Private Sub TxtBotao_DblClick(Index As Integer)
    Idx = Index: AjusteBotao
End Sub
Private Sub TxtBotao_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        If Trim(TxtBotao(Index)) = "X" Then Idx = Index: AjusteBotao
    End If
End Sub
Private Sub TxtBotao_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub TxtBotao_LostFocus(Index As Integer)
    TxtBotao(Index).BackColor = &H80000005
End Sub
Private Sub AjusteBotao()
    If TxtBotao(Idx).ToolTipText = "" Then Exit Sub
    If Trim(TxtBotao(Idx)) = "" Then TxtBotao(Idx) = "X": GoTo 100
    If Trim(TxtBotao(Idx)) = "X" Then TxtBotao(Idx) = "": GoTo 100
100
    Botao = ""
    For A = 1 To 20
        If TxtBotao(A) = "X" Then
            Botao = Botao + "X"
        Else
            Botao = Botao + " "
        End If
    Next A
    SQL = "UPDATE MnuVinculo Set"
    SQL = SQL + " BotaoAcesso = " + AspTip + Botao + AspTip
    SQL = SQL + " WHERE "
    SQL = SQL + " MnuVinculo.Usuario = " + AspTip + Usuario + AspTip + " And MnuVinculo.Programa = " + AspTip + Programa + AspTip
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
End Sub
Private Sub TxtPasta_GotFocus(Index As Integer)
    TxtPasta(Index).SelStart = 0
    TxtPasta(Index).SelLength = Len(TxtPasta(Index))
    TxtPasta(Index).BackColor = &H80000016
End Sub
Private Sub TxtPasta_DblClick(Index As Integer)
    Idx = Index: AjustePasta
End Sub
Private Sub TxtPasta_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        If Trim(TxtPasta(Index)) = "X" Then Idx = Index: AjustePasta
    End If
End Sub
Private Sub TxtPasta_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub TxtPasta_LostFocus(Index As Integer)
    TxtPasta(Index).BackColor = &H80000005
End Sub
Private Sub AjustePasta()
    If TxtPasta(Idx).ToolTipText = "" Then Exit Sub
    If Trim(TxtPasta(Idx)) = "" Then TxtPasta(Idx) = "X": GoTo 100
    If Trim(TxtPasta(Idx)) = "X" Then TxtPasta(Idx) = "": GoTo 100
100
    Pasta = ""
    For A = 1 To 20
        If TxtPasta(A) = "X" Then
            Pasta = Pasta + "X"
        Else
            Pasta = Pasta + " "
        End If
    Next A
    SQL = "UPDATE MnuVinculo Set"
    SQL = SQL + " PastaAcesso = " + AspTip + Pasta + AspTip
    SQL = SQL + " WHERE "
    SQL = SQL + " MnuVinculo.Usuario = " + AspTip + Usuario + AspTip + " And MnuVinculo.Programa = " + AspTip + Programa + AspTip
    Set TblUsuario = AbreTabela.SqlSELECT(SQL)
End Sub
Private Sub ListaUsuarioVinculo_Click()
    Usuario = ListaUsuarioVinculo
    LblDispUsu = Usuario
    UsuarioLista = Usuario
    ListaUsuarioPrograma.Clear
    ListaUsuarioProgramaOk.Clear
    SQL = "SELECT Codigo FROM MnuPrograma WHERE Codigo NOT IN ("
    SQL = SQL + "SELECT Programa FROM MnuVinculo WHERE Botao = " + AspTip + "X" + AspTip + " AND Usuario = " + AspTip + Usuario + AspTip + ")"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            If Not (IsNull(TblCons("Codigo"))) Then ListaUsuarioPrograma.AddItem (TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    SQL = "SELECT Programa FROM MnuVinculo WHERE Botao = " + AspTip + "X" + AspTip + " AND Usuario = " + AspTip + Usuario + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        While Not (TblCons.EOF)
            If Not (IsNull(TblCons("Programa"))) Then ListaUsuarioProgramaOk.AddItem (TblCons("Programa"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub CmdUsuOk_Click()
    Screen.MousePointer = vbHourglass
    If ListaUsuarioProgramaOk.ListCount <> 0 Then
       SQL = "DELETE MnuVinculo WHERE "
       SQL = SQL + " Programa IN("
       For A = 0 To ListaUsuarioPrograma.ListCount - 1
           SQL = SQL + AspTip + ListaUsuarioPrograma.List(A) + AspTip
           If A <> ListaUsuarioPrograma.ListCount - 1 Then SQL = SQL + ","
       Next A
       SQL = SQL + ")"
       SQL = SQL + " AND Usuario = " + AspTip + UsuarioLista + AspTip
    End If
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaUsuarioProgramaOk.ListCount - 1
        SQL = "SELECT * FROM MnuVinculo WHERE Programa = " + AspTip + ListaUsuarioProgramaOk.List(A) + AspTip
        SQL = SQL + " AND Usuario = " + AspTip + UsuarioLista + AspTip
        SQL = SQL + " AND Botao = " + AspTip + "X" + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
                SQL = "INSERT INTO MnuVinculo(Usuario, Programa,Botao)"
                SQL = SQL + " VALUES( "
                SQL = SQL + AspTip + UsuarioLista + AspTip + ", "
                SQL = SQL + AspTip + ListaUsuarioProgramaOk.List(A) + AspTip + ","
                SQL = SQL + AspTip + "X" + AspTip + ")"
                AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
    Next A
    Screen.MousePointer = 0
    ListaUsuarioPrograma.Clear
    ListaUsuarioProgramaOk.Clear
End Sub
Private Sub CmdUsuCancel_Click()
    FraVinculo.Visible = True
    FraDuplica.Visible = False
    FraUsuario.Visible = False
    CarregarSistema
    LblDispUsu = ""
    ListaUsuarioPrograma.Clear
    ListaUsuarioProgramaOk.Clear
End Sub
Private Sub ListaUsuarioPrograma_Click()
    LblDispUsu = ListaUsuarioPrograma
End Sub
Private Sub ListaUsuarioPrograma_DblClick()
    Pos = ListaUsuarioPrograma.ListIndex
    Lista = ListaUsuarioPrograma
    If Lista = "" Then Exit Sub
    ListaUsuarioProgramaOk.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaUsuarioPrograma.ListCount - 1
        If ListaUsuarioPrograma.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaUsuarioPrograma.List(A)
        End If
    Next A
    ListaUsuarioPrograma.Clear
    For A = 1 To AA
        ListaUsuarioPrograma.AddItem (Cpo(A))
    Next A
    On Error Resume Next
    If Pos > ListaUsuarioPrograma.ListCount - 1 Then Pos = ListaUsuarioPrograma.ListCount - 1
    ListaUsuarioPrograma.ListIndex = Pos
    ListaUsuarioPrograma.TopIndex = Pos
    ListaUsuarioPrograma.SetFocus
End Sub
Private Sub ListaUsuarioProgramaOk_Click()
    LblDispUsu = ListaUsuarioProgramaOk
End Sub
Private Sub ListaUsuarioProgramaOk_DblClick()
    Pos = ListaUsuarioProgramaOk.ListIndex
    Lista = ListaUsuarioProgramaOk
    If Lista = "" Then Exit Sub
    ListaUsuarioPrograma.AddItem (Lista)
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaUsuarioProgramaOk.ListCount - 1
        If ListaUsuarioProgramaOk.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaUsuarioProgramaOk.List(A)
        End If
    Next A
    ListaUsuarioProgramaOk.Clear
    For A = 1 To AA
        ListaUsuarioProgramaOk.AddItem (Cpo(A))
    Next A
    On Error Resume Next
    If Pos > ListaUsuarioProgramaOk.ListCount - 1 Then Pos = ListaUsuarioProgramaOk.ListCount - 1
    
    ListaUsuarioProgramaOk.ListIndex = Pos
    ListaUsuarioProgramaOk.TopIndex = Pos

    ListaUsuarioProgramaOk.SetFocus
End Sub
Private Sub CmdExcluir_Click()
    If ListaPrograma.ListIndex < 0 Then
       MsgBox "Selecione um Programa ...", vbInformation, "Atenção ! ! !"
       ListaPrograma.SetFocus
       Exit Sub
    End If
    Programa = Trim(Left(ListaPrograma, 26))
    Msg = MsgBox("Deseja Realmente Excluir o Programa e os Vinculos para " + Programa, vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
    If Msg = vbNo Then Exit Sub
    SQL = "DELETE  MnuVinculo WHERE SUBSTR(Programa,1,25) = " + MSqlStr(Programa)
    AbreTabela.SqlSELECT (SQL)
    SQL = "DELETE  MnuPrograma WHERE SUBSTR(Codigo,1,25) = " + MSqlStr(Programa)
    AbreTabela.SqlSELECT (SQL)
    SQL = "DELETE  MnuPasta WHERE SUBSTR(Programa,1,25) = " + MSqlStr(Programa)
    AbreTabela.SqlSELECT (SQL)
    SQL = "DELETE  MnuBotao WHERE SUBSTR(Programa,1,25) = " + MSqlStr(Programa)
    AbreTabela.SqlSELECT (SQL)
    ListaPrograma.RemoveItem (ListaPrograma.ListIndex)
    ListaUsuario.Clear
    ListaAtivo.Clear
End Sub
Private Sub CmdClassificar_Click()
    '****************************************************************************************************************************
    SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + "          SELECT Codigo," + Chr(13)
    SQL = SQL + "          CASE WHEN Codigo = Nome AND SUBSTR(Codigo,1,1)<>'*' THEN" + Chr(13)
    SQL = SQL + "            '' " + Chr(13)
    SQL = SQL + "          ELSE " + Chr(13)
    SQL = SQL + "            Nome " + Chr(13)
    SQL = SQL + "          END  " + Chr(13)
    SQL = SQL + "          AS Nome " + Chr(13)
    SQL = SQL + "          FROM MnuPrograma" + Chr(13)
    SQL = SQL + "          WHERE " + Chr(13)
    SQL = SQL + "          Codigo = " + AspTip + "*" + Sistema + AspTip + Chr(13)
    SQL = SQL + "          OR " + Chr(13)
    SQL = SQL + "          LPAD(Codigo," + CStr(Len(Sistema)) + ") = " + AspTip + Sistema + AspTip + Chr(13)
    SQL = SQL + "          OR " + Chr(13)
    SQL = SQL + "          LPAD(Codigo," + CStr(Len(SistemaAux)) + ") = " + AspTip + SistemaAux + AspTip + Chr(13)
    SQL = SQL + "         )" + Chr(13)
    If Classificar = False Then
       Classificar = True
       SQL = SQL + " ORDER BY Codigo"
    Else
       SQL = SQL + " ORDER BY Nome"
       Classificar = False
    End If
    Set TblPrograma = AbreTabela.SqlSELECT(SQL)
    ListaPrograma.Clear
    On Error Resume Next
    TblPrograma.MoveFirst
    While Not (TblPrograma.EOF)
        Ms = Left(TblPrograma("Codigo") + Space(25), 25)
        If Trim(TblPrograma("Codigo")) <> Trim(TblPrograma("Nome")) Then
            Ms = Ms + " [" + Trim(TblPrograma("Nome")) + "]"
        End If
       ListaPrograma.AddItem (Ms)
        TblPrograma.MoveNext
    Wend
    Set TblPrograma = Nothing
    ListaPrograma.SetFocus
End Sub
Private Sub CarregarDbas()
    Dim Sistema(99)
       
    Qtd = 0
    '*********************************************************************************************************************************
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Arquivo")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Cadastro")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*CadastroPadrao")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Cartao")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Compra")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Contabil")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Combustivel")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*CrossDock")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Caf")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Cdm")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Cep")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Estoque")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Folha")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Frota")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Livro")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Financeiro")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Gerencial")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Menu")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Pagar")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Pcp")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*PPCP")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Portaria")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*VendaOrc")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Store")
    Qtd = Qtd + 1: Sistema(Qtd) = UCase("*StorePro")
    '*********************************************************************************************************************************
    If TipoOracle = "INDUSTRIA" Then
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Agricola")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*CCorrente")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Cpc")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Receber")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Transportador")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Venda")
    End If
    '*********************************************************************************************************************************
    If TipoOracle = "COMERCIO" Then
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Receber")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Venda")
    End If
    '*********************************************************************************************************************************
    If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Carteira")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Cobranca")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*SIC")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*Varejo")
        Qtd = Qtd + 1: Sistema(Qtd) = UCase("*VendaVarejo")
    End If
    '*********************************************************************************************************************************
    SQL = "DELETE MnuVinculo WHERE SUBSTR(Programa ,1,1) = '*' AND " + Chr(13)
    SQL = SQL + " Programa NOT IN (" + Chr(13)
    For A = 1 To Qtd
        SQL = SQL + MSqlStr(Sistema(A))
        If A <> Qtd Then SQL = SQL + "," + Chr(13)
    Next A
    SQL = SQL + ")"
    AbreTabela.SqlSELECT (SQL)
    '*********************************************************************************************************************************
    SQL = "DELETE MnuPrograma WHERE SUBSTR(Codigo ,1,1) = '*' AND " + Chr(13)
    SQL = SQL + " Codigo NOT IN (" + Chr(13)
    For A = 1 To Qtd
        SQL = SQL + MSqlStr(Sistema(A))
        If A <> Qtd Then SQL = SQL + "," + Chr(13)
    Next A
    SQL = SQL + ")"
    AbreTabela.SqlSELECT (SQL)
    '*********************************************************************************************************************************
    SQL = "INSERT INTO MnuVinculo (Programa,Botao,Usuario,BotaoAcesso,PastaAcesso) " + Chr(13)
    SQL = SQL + " SELECT Codigo,'X','LINNER','XXXXXXXXXXXXXXXXXXX','XXXXXXXXXXXXXXXXXXX' FROM MnuPrograma" + Chr(13)
    SQL = SQL + " MINUS" + Chr(13)
    SQL = SQL + " SELECT Programa,'X','LINNER','XXXXXXXXXXXXXXXXXXX','XXXXXXXXXXXXXXXXXXX' FROM MnuVinculo" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Usuario = 'LINNER'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO MnuVinculo (Programa,Botao,Usuario,BotaoAcesso,PastaAcesso) " + Chr(13)
    SQL = SQL + " SELECT Codigo,'X'," + MSqlStr(CaminhoOracle) + ",'XXXXXXXXXXXXXXXXXXX','XXXXXXXXXXXXXXXXXXX' FROM MnuPrograma" + Chr(13)
    SQL = SQL + " MINUS" + Chr(13)
    SQL = SQL + " SELECT Programa,'X'," + MSqlStr(CaminhoOracle) + ",'XXXXXXXXXXXXXXXXXXX','XXXXXXXXXXXXXXXXXXX' FROM MnuVinculo" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(CaminhoOracle)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

