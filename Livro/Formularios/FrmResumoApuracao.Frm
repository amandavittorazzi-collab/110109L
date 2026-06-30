VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Begin VB.Form FrmResumoApuracao
   Caption         =   "Cadastro de Resumo de Apurações"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   BeginProperty Font
     Name = "Arial"
     Size = 8.25
     Charset = 0
     Weight = 400
     Underline = 0           'False
     Italic = 0              'False
     Strikethrough = 0       'False
   EndProperty
   Icon            =   "FrmResumoApuracao.Frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
   Height          =   5925
   Left            =   60
   TabIndex        =   0
   Top             =   420
   Width           =   11355
      Begin VB.Label LblEmpMesAno 
         AutoSize        =   -1  'True
         Caption         =   "&EmpMesAno :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   1
         Top             =   150
         Width           =   405
      End
      Begin VB.TextBox TxtEmpMesAno
         Alignment       =   2  'Center
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   7
         TabIndex        =   2
         Top             =   150
         Width           =   840
      End
      Begin VB.Label LblDebito 
         AutoSize        =   -1  'True
         Caption         =   "&Debito :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   3
         Top             =   510
         Width           =   405
      End
      Begin VB.TextBox TxtDebito
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   4
         Top             =   510
         Width           =   1920
      End
      Begin VB.Label LblDebitoDocFiscal 
         AutoSize        =   -1  'True
         Caption         =   "&DebitoDocFiscal :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   5
         Top             =   870
         Width           =   405
      End
      Begin VB.TextBox TxtDebitoDocFiscal
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   6
         Top             =   870
         Width           =   1920
      End
      Begin VB.Label LblDebitoAjuste 
         AutoSize        =   -1  'True
         Caption         =   "&DebitoAjuste :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   7
         Top             =   1230
         Width           =   405
      End
      Begin VB.TextBox TxtDebitoAjuste
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   8
         Top             =   1230
         Width           =   1920
      End
      Begin VB.Label LblCreditoEstorno 
         AutoSize        =   -1  'True
         Caption         =   "&CreditoEstorno :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   9
         Top             =   1590
         Width           =   405
      End
      Begin VB.TextBox TxtCreditoEstorno
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   10
         Top             =   1590
         Width           =   1920
      End
      Begin VB.Label LblCredito 
         AutoSize        =   -1  'True
         Caption         =   "&Credito :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   11
         Top             =   1950
         Width           =   405
      End
      Begin VB.TextBox TxtCredito
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   12
         Top             =   1950
         Width           =   1920
      End
      Begin VB.Label LblCreditoDocFiscal 
         AutoSize        =   -1  'True
         Caption         =   "&CreditoDocFiscal :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   13
         Top             =   2310
         Width           =   405
      End
      Begin VB.TextBox TxtCreditoDocFiscal
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   14
         Top             =   2310
         Width           =   1920
      End
      Begin VB.Label LblDebitoEstorno 
         AutoSize        =   -1  'True
         Caption         =   "&DebitoEstorno :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   15
         Top             =   2670
         Width           =   405
      End
      Begin VB.TextBox TxtDebitoEstorno
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   16
         Top             =   2670
         Width           =   1920
      End
      Begin VB.Label LblSaldoAnterior 
         AutoSize        =   -1  'True
         Caption         =   "&SaldoAnterior :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   17
         Top             =   3030
         Width           =   405
      End
      Begin VB.TextBox TxtSaldoAnterior
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   18
         Top             =   3030
         Width           =   1920
      End
      Begin VB.Label LblSaldoDevedor 
         AutoSize        =   -1  'True
         Caption         =   "&SaldoDevedor :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   19
         Top             =   3390
         Width           =   405
      End
      Begin VB.TextBox TxtSaldoDevedor
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   20
         Top             =   3390
         Width           =   1920
      End
      Begin VB.Label LblDeducoes 
         AutoSize        =   -1  'True
         Caption         =   "&Deducoes :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   21
         Top             =   3750
         Width           =   405
      End
      Begin VB.TextBox TxtDeducoes
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   22
         Top             =   3750
         Width           =   1920
      End
      Begin VB.Label LblIcmsRecolher 
         AutoSize        =   -1  'True
         Caption         =   "&IcmsRecolher :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   4180
         TabIndex        =   23
         Top             =   150
         Width           =   405
      End
      Begin VB.TextBox TxtIcmsRecolher
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   5350
         MaxLength       =   16
         TabIndex        =   24
         Top             =   150
         Width           =   1920
      End
      Begin VB.Label LblSaldoCRedor 
         AutoSize        =   -1  'True
         Caption         =   "&SaldoCRedor :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   4180
         TabIndex        =   25
         Top             =   510
         Width           =   405
      End
      Begin VB.TextBox TxtSaldoCRedor
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   5350
         MaxLength       =   16
         TabIndex        =   26
         Top             =   510
         Width           =   1920
      End
      Begin VB.Label LblValorEsExtra 
         AutoSize        =   -1  'True
         Caption         =   "&ValorEsExtra :"
         BeginProperty Font
             Name = "Arial"
             Size = 8.25
             Charset = 0
             Weight = 400
             Underline = 0           'False
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   4180
         TabIndex        =   27
         Top             =   870
         Width           =   405
      End
      Begin VB.TextBox TxtValorEsExtra
         Alignment       =   1  'Right Justify
        BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   5350
         MaxLength       =   16
         TabIndex        =   28
         Top             =   870
         Width           =   1920
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   29
         Top             =   5100
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851}
             Name = "Arial"
             Size = 8.25
             Charset = 1
             Weight = 400
             Italic = 0              'False
             Strikethrough = 0       'False
         EndProperty
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmResumoApuracao.Frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmResumoApuracao.Frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   32
         Top             =   5160
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   327682
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4020
         TabIndex        =   33
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmResumoApuracao.Frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   34
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmResumoApuracao.Frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar
         Height = 360
         Left = 4740
         TabIndex        =   35
         Top             = 5160
         Visible         = 0             'False
         Width           = 360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmResumoApuracao.Frx":2612
      End
      Begin VB.OptionButton OptEmpMesAno
         Caption         =   "EmpMesAno"
         BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   5535
         TabIndex        =   36
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpMesAno
         Caption         =   "EmpMesAno"
         BeginProperty Font
           Name = "Arial"
           Charset = 0
           Size = 8.25
           Weight = 400
           Underline = 0           'False
           Italic = 0              'False
           Strikethrough = 0       'False
         EndProperty
         Height          =   315
         Left            =   7360
         TabIndex        =   37
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir
         Left            =   10620
         Top             =   3840
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox = -1   'True
         WindowMaxButton = -1    'True
         WindowMinButton = -1    'True
         WindowState = 2
         PrintFileLinesPerPage = 60
         WindowShowSearchBtn=   -1      'True
         WindowShowPrintSetupBtn = -1   'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes
         Left = 10740
         Top = 120
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor = -2147483643
         ImageWidth = 16
         ImageHeight = 16
         MaskColor = 12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628}
            NumListImages = 9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628}
               Picture         =   "FrmResumoApuracao.Frx":4CBC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar
           Height = 540
             Left = 10680
             TabIndex = 5555
             ToolTipText = "Efetivar"
             Top = 4440
             Width = 540
             _Version        =   65536
             _ExtentX        =   953
             _ExtentY        =   953
             _StockProps     =   78
             AutoSize = 1
            Picture         =   "FrmResumoApuracao.Frx":4FD6
           End
            Begin VB.Label LblNavegacao
               Alignment = 2          'Center
               BackColor = &H8000000D
               BeginProperty Font
                 Name = "Arial"
                 Size = 9.75
                 Charset = 0
                  Weight = 700
                  Underline = 0           'False
                  Italic = 0              'False
                  Strikethrough = 0       'False
               EndProperty
               ForeColor = &H80000005
               Height = 225
              Left = 150
              TabIndex = 51
              Top = 4770
              Width = 10500
            End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes
      Align           =   1               'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   38
      Top = 0
      Width = 11475
      _ExtentX        =   20241
      _ExtentY        =   635
      ButtonWidth = 609
      ButtonHeight = 582
      Appearance = 1
      Style = 1
      ImageList = "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628}
         NumButtons = 11
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdIncluir"
            Object.ToolTipText = "Incluir"
            ImageIndex = 1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdExcluir"
            Object.ToolTipText = "Excluir"
            ImageIndex = 2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdAlterar"
            Object.ToolTipText = "Alterar"
            ImageIndex = 3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdVerificar"
            Object.ToolTipText = "Verificar"
            ImageIndex = 4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdConsultar"
            Object.ToolTipText = "Consultar"
            ImageIndex = 5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdGrid"
            Object.ToolTipText = "Grid"
            ImageIndex = 6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdListar"
            Object.ToolTipText = "Listar"
            ImageIndex = 7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Style = 3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdSair"
            Object.ToolTipText = "Sair"
            ImageIndex = 8
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Style = 3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Key = "CmdSobre"
            Object.ToolTipText = "Informações Operacionais"
            ImageIndex = 9
         EndProperty
      EndProperty
      BorderStyle = 1
   End
End
Attribute VB_Name = "FrmResumoApuracao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
DIM A AS Integer
DIM Opcao As String
DIM TblResumoApuracao As Recordset
DIM TblResumoApuracaoAux As Recordset
DIM EmpMesAno As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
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
'********************************************************************************
'                    HELP
'********************************************************************************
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
'********************************************************************************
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
    OptEmpMesAno.Visible = False
    OptEmpMesAno.Visible = False
    OptEmpMesAno.Value = False
    OptEmpMesAno.Value = False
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
    TxtEmpMesAno.Enabled = True
    TxtDebito.Enabled = True
    TxtDebitoDocFiscal.Enabled = True
    TxtDebitoAjuste.Enabled = True
    TxtCreditoEstorno.Enabled = True
    TxtCredito.Enabled = True
    TxtCreditoDocFiscal.Enabled = True
    TxtDebitoEstorno.Enabled = True
    TxtSaldoAnterior.Enabled = True
    TxtSaldoDevedor.Enabled = True
    TxtDeducoes.Enabled = True
    TxtIcmsRecolher.Enabled = True
    TxtSaldoCRedor.Enabled = True
    TxtValorEsExtra.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpMesAno.Enabled = False
    TxtDebito.Enabled = False
    TxtDebitoDocFiscal.Enabled = False
    TxtDebitoAjuste.Enabled = False
    TxtCreditoEstorno.Enabled = False
    TxtCredito.Enabled = False
    TxtCreditoDocFiscal.Enabled = False
    TxtDebitoEstorno.Enabled = False
    TxtSaldoAnterior.Enabled = False
    TxtSaldoDevedor.Enabled = False
    TxtDeducoes.Enabled = False
    TxtIcmsRecolher.Enabled = False
    TxtSaldoCRedor.Enabled = False
    TxtValorEsExtra.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblResumoApuracao.EOF Or  TblResumoApuracao.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ResumoApuracao WHERE EmpMesAno = " + MSqlSTR(TblResumoApuracao("EmpMesAno"))
    Set TblResumoApuracaoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblResumoApuracaoAux("EmpMesAno"))) Then TxtEmpMesAno = Trim(TblResumoApuracaoAux("EmpMesAno")) Else TxtEmpMesAno = ""
    If Not (IsNull(TblResumoApuracaoAux("Debito"))) Then TxtDebito = MFormat(TblResumoApuracaoAux("Debito"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("DebitoDocFiscal"))) Then TxtDebitoDocFiscal = MFormat(TblResumoApuracaoAux("DebitoDocFiscal"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("DebitoAjuste"))) Then TxtDebitoAjuste = MFormat(TblResumoApuracaoAux("DebitoAjuste"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("CreditoEstorno"))) Then TxtCreditoEstorno = MFormat(TblResumoApuracaoAux("CreditoEstorno"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("Credito"))) Then TxtCredito = MFormat(TblResumoApuracaoAux("Credito"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("CreditoDocFiscal"))) Then TxtCreditoDocFiscal = MFormat(TblResumoApuracaoAux("CreditoDocFiscal"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("DebitoEstorno"))) Then TxtDebitoEstorno = MFormat(TblResumoApuracaoAux("DebitoEstorno"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("SaldoAnterior"))) Then TxtSaldoAnterior = MFormat(TblResumoApuracaoAux("SaldoAnterior"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("SaldoDevedor"))) Then TxtSaldoDevedor = MFormat(TblResumoApuracaoAux("SaldoDevedor"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("Deducoes"))) Then TxtDeducoes = MFormat(TblResumoApuracaoAux("Deducoes"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("IcmsRecolher"))) Then TxtIcmsRecolher = MFormat(TblResumoApuracaoAux("IcmsRecolher"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("SaldoCRedor"))) Then TxtSaldoCRedor = MFormat(TblResumoApuracaoAux("SaldoCRedor"),"999999999999#,##")
    If Not (IsNull(TblResumoApuracaoAux("ValorEsExtra"))) Then TxtValorEsExtra = MFormat(TblResumoApuracaoAux("ValorEsExtra"),"999999999999#,##")
    EmpMesAno = TxtEmpMesAno
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtEmpMesAno <> "" Then
       LblNavegacao = TxtEmpMesAno + " "+ TxtEmpMesAno
       LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    IF TxtEmpMesAno = "" Then Exit Sub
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
   DIM Cpo(99) As String
   DIM CpoDad As String
   DIM CpoMas(99) As String
   DIM CpoTxt(99) As String
   DIM CpoOk As Boolean
   NCpo = 0
   NCpo = NCpo + 1 : Cpo(NCpo) = "EmpMesAno" : CpoTxt(NCpo) = TxtEmpMesAno  : CpoMas(NCpo) = "##-####"
   NCpo = NCpo + 1 : Cpo(NCpo) = "Debito" : CpoTxt(NCpo) = TxtDebito  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "DebitoDocFiscal" : CpoTxt(NCpo) = TxtDebitoDocFiscal  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "DebitoAjuste" : CpoTxt(NCpo) = TxtDebitoAjuste  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "CreditoEstorno" : CpoTxt(NCpo) = TxtCreditoEstorno  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "Credito" : CpoTxt(NCpo) = TxtCredito  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "CreditoDocFiscal" : CpoTxt(NCpo) = TxtCreditoDocFiscal  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "DebitoEstorno" : CpoTxt(NCpo) = TxtDebitoEstorno  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "SaldoAnterior" : CpoTxt(NCpo) = TxtSaldoAnterior  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "SaldoDevedor" : CpoTxt(NCpo) = TxtSaldoDevedor  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "Deducoes" : CpoTxt(NCpo) = TxtDeducoes  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "IcmsRecolher" : CpoTxt(NCpo) = TxtIcmsRecolher  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "SaldoCRedor" : CpoTxt(NCpo) = TxtSaldoCRedor  : CpoMas(NCpo) = "999999999999#.##"
   NCpo = NCpo + 1 : Cpo(NCpo) = "ValorEsExtra" : CpoTxt(NCpo) = TxtValorEsExtra  : CpoMas(NCpo) = "999999999999#.##"
   If Opcao = "E" Then
       Screen.MousePointer = vbHourglass
       SQL = "DELETE FROM ResumoApuracao WHERE EmpMesAno = " + MSqlSTR(TxtEmpMesAno)
       On Error GoTo Integridade 
       AbreTabela.SqlSELECT(SQL)
       Screen.MousePointer = 0
       Goto ExitSub
   End If
   If Opcao = "I" Then
       Screen.MousePointer = vbHourglass
       SQL = "INSERT INTO ResumoApuracao(" + CHR(13)
       CpoOk = False
       For A = 1 To NCpo
           If Trim(CpoTxt(A)) <> "" Then
               If CpoOk = True Then SQL = SQL + " , " + CHR(13)
               CpoOk = True
               SQL = SQL + Cpo(A)
            End If
       Next A
       SQL = SQL + " )" + Chr(13)
       SQL = SQL + "VALUES( " + Chr(13)
       CpoOk = False
       For A = 1 To NCpo
           If Trim(CpoTxt(A)) <> "" Then
               If CpoOk = True Then SQL = SQL + " , " + CHR(13)
               CpoOk = True
               If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                   SQL = SQL + MSqlSTR(MFormat(CpoTxt(A),CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                   SQL = SQL + MSqlSTR(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2))))
                End If
                If CpoMas(A) = "##/##/####" Then
                   SQL = SQL + MSqlDat(MFormatDH(CpoTxt(A),CpoMas(A),False))
                End If
           End If
       Next A
       SQL = SQL + " )" + CHR(13)
       AbreTabela.SqlSELECT(SQL)
       Screen.MousePointer = 0
       Goto ExitSub
   End If
   If Opcao <> "I" Then
       Screen.MousePointer = vbHourglass
       SQL = "UPDATE ResumoApuracao SET " + CHR(13)
       For A = 1 To NCpo
           If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                   CpoDad = MSqlSTR(MFormat(CpoTxt(A),CpoMas(A)))
                End If
                If Left(CpoMas(A), 1) = "A" Then
                   CpoDad = MSqlSTR(Trim(Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))))
                End If
                If CpoMas(A) = "##/##/####" Then
                   CpoDad = MSqlDat(MFormatDH(CpoTxt(A),CpoMas(A),False))
                End If
                If A <> NCpo Then
                    SQL = SQL + Cpo(A) + " = " + CpoDad + " ," + CHR(13)
                Else
                    SQL = SQL + Cpo(A) + " = " + CpoDad
                End If
           Else
                If A <> NCpo Then
                     SQL = SQL + Cpo(A) + " = NULL , " + Chr(13)
                Else
                     SQL = SQL + Cpo(A) + " = NULL
                End If
           End If
       Next A
       SQL = SQL + CHR(13) + "WHERE EmpMesAno = " + MSqlSTR(EmpMesAno)
       AbreTabela.SqlSELECT(SQL)
       Screen.MousePointer = 0
   End If
   Goto ExitSub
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
    If TxtEmpMesAno = "" Then Exit Sub
    FocoPoint = False
    TxtEmpMesAno = ""
    TxtDebito = ""
    TxtDebitoDocFiscal = ""
    TxtDebitoAjuste = ""
    TxtCreditoEstorno = ""
    TxtCredito = ""
    TxtCreditoDocFiscal = ""
    TxtDebitoEstorno = ""
    TxtSaldoAnterior = ""
    TxtSaldoDevedor = ""
    TxtDeducoes = ""
    TxtIcmsRecolher = ""
    TxtSaldoCRedor = ""
    TxtValorEsExtra = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtEmpMesAno.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
   Dim Controle As Control
   SQL = " SELECT " + Chr(13)
   SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
   SQL = SQL + " FROM " + Chr(13)
   SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
   SQL = SQL + " WHERE " + Chr(13)
   SQL = SQL +"  TABLE_NAME = " + MSqlSTR(UCase("ResumoApuracao")) + Chr(13)
   SQL = SQL + " AND " + Chr(13)
   SQL = SQL + " OWNER =" + MSqlSTR(UCase(CaminhoOracle))
   SQL = SQL + " AND " + Chr(13)
   SQL = SQL + " NULLABLE = " + MSqlSTR("N") + Chr(13)
   Set TblCons = AbreTabela.SqlSELECT(SQL)
   IF NOT(TblCons.EOF) THEN 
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
   '****************************************************************************************************************************
   'If TxtEmpMesAno  = "" Then TxtEmpMesAno.SetFocus : Exit Sub
   'If TxtDebito  = "" Then TxtDebito.SetFocus : Exit Sub
   'If TxtDebitoDocFiscal  = "" Then TxtDebitoDocFiscal.SetFocus : Exit Sub
   'If TxtDebitoAjuste  = "" Then TxtDebitoAjuste.SetFocus : Exit Sub
   'If TxtCreditoEstorno  = "" Then TxtCreditoEstorno.SetFocus : Exit Sub
   'If TxtCredito  = "" Then TxtCredito.SetFocus : Exit Sub
   'If TxtCreditoDocFiscal  = "" Then TxtCreditoDocFiscal.SetFocus : Exit Sub
   'If TxtDebitoEstorno  = "" Then TxtDebitoEstorno.SetFocus : Exit Sub
   'If TxtSaldoAnterior  = "" Then TxtSaldoAnterior.SetFocus : Exit Sub
   'If TxtSaldoDevedor  = "" Then TxtSaldoDevedor.SetFocus : Exit Sub
   'If TxtDeducoes  = "" Then TxtDeducoes.SetFocus : Exit Sub
   'If TxtIcmsRecolher  = "" Then TxtIcmsRecolher.SetFocus : Exit Sub
   'If TxtSaldoCRedor  = "" Then TxtSaldoCRedor.SetFocus : Exit Sub
   'If TxtValorEsExtra  = "" Then TxtValorEsExtra.SetFocus : Exit Sub
   '****************************************************************************************************************************
    If Opcao <> "C"then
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
       '****************************************************************************************************************************
       CmdOkEfetivar.Visible = True
       '****************************************************************************************************************************
       DoEvents
       TxtEmpMesAno.SetFocus
       Exit Sub
   End If
   If Button.Key = "CmdExcluir" Then
       Opcao = "E"
       Desativa_Botao
       Gravar.Caption = "&Excluir"
       Gravar.Enabled = False
       DoEvents
       TxtEmpMesAno.SetFocus
       Exit Sub
   End If
   If Button.Key = "CmdAlterar" Then
       Opcao = "A"
       Desativa_Botao
       Gravar.Caption = "&Alterar"
       Gravar.Enabled = False
       '****************************************************************************************************************************
       CmdOkEfetivar.Visible = True
       '****************************************************************************************************************************
       DoEvents
       TxtEmpMesAno.SetFocus
       Exit Sub
   End If
   If Button.Key = "CmdVerificar" Then
       Opcao = "V"
       Desativa_Botao
       Gravar.Caption = "&Ok"
       Gravar.Enabled = False
       DoEvents
       TxtEmpMesAno.SetFocus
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
       OptEmpMesAno.Visible = True
       OptEmpMesAno.Visible = True
       Navega.Visible = True
       DoEvents
       OptEmpMesAno.SetFocus
       Exit Sub
   End If
   If Button.Key = "CmdListar" Then
      Screen.MousePointer = vbHourglass
      Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
      Imprimir.ReportFileName = CaminhoRelatorio + "ResumoApuracao.Rpt"
      Imprimir.WindowTitle = "Relatório de Cadastro de ResumoApuracao"
      Imprimir.Action = 1
      Screen.MousePointer = 0
       Exit Sub
   End If
   If Button.Key = "CmdGrid" Then
       FrmGridResumoApuracao.Show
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
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
         If EmpMesAno <> TxtEmpMesAno Then
             SQL = "SELECT EmpMesAno FROM CadResumoApuracao WHERE EmpMesAno = " + MSqlSTR(TxtEmpMesAno)
             Set TblResumoApuracao= AbreTabela.SqlSELECT(SQL)
             If Not (TblResumoApuracao.EOF) Then
               MsgBox "Já Cadastrado",vbInformation, "Atenção"
               TxtEmpMesAno.SetFocus
               Exit Sub
             End If
             Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que"+ Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
             If Msg = vbNo Then
               Proximo.SetFocus
               Exit Sub
             End If
         End If
         Gravar_Tabela
    End If
    'OptEmpMesAno_Click
    'Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        Goto 10
    End If
    Gravar_Tabela
    '--------------------------------------------------------------
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
        Limpa_Campos
    'End If
    '--------------------------------------------------------------
    10
    Gravar.Enabled = False
    TxtEmpMesAno.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 then 
        If Opcao <> "I" Then
           Limpa_Campos
        End If
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblResumoApuracao.MoveFirst
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    If TblResumoApuracao.BOF Then Exit Sub
    TblResumoApuracao.MovePrevious
    If TblResumoApuracao.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Anterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Proximo_Click()
    If TblResumoApuracao.EOF Then Exit Sub
    TblResumoApuracao.MoveNext
    If TblResumoApuracao.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao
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
    TblResumoApuracao.MoveLast
    Ler_Tabela
    NavegaPosicao
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub NavegaPosicao()
    On Error Resume Next
    Navega.SelStart = TblResumoApuracao.AbsolutePosition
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
    TblResumoApuracao.MoveFirst
    TblResumoApuracao.Move Clng (Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpMesAno_Click()
   Screen.MousePointer = vbHourglass
   Limpa_Campos
   On Error Resume Next
   Navega.Min = 0
   SQL = "SELECT Count(*) FROM ResumoApuracao
   Set TblCons = AbreTabela.SqlSELECT(SQL)
   If Not IsNull (TblCons(0)) then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End if
   Set TblCons = Nothing
   '****************************************************************************************************************************
   SQL = "SELECT EmpMesAno FROM ResumoApuracao"
   SQL = SQL +" ORDER BY EmpMesAno"
   Set TblResumoApuracao = AbreTabela.SqlSELECT(SQL)
   TblResumoApuracao.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
   Proximo.SetFocus
End Sub
Private Sub OptEmpMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptEmpMesAno_Click()
   Screen.MousePointer = vbHourglass
   Limpa_Campos
   On Error Resume Next
   Navega.Min = 0
   SQL = "SELECT Count(*) FROM ResumoApuracao
   Set TblCons = AbreTabela.SqlSELECT(SQL)
   If Not IsNull (TblCons(0)) then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End if
   Set TblCons = Nothing
   '****************************************************************************************************************************
   SQL = "SELECT EmpMesAno FROM ResumoApuracao"
   SQL = SQL +" ORDER BY EmpMesAno"
   Set TblResumoApuracao = AbreTabela.SqlSELECT(SQL)
   TblResumoApuracao.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
   Proximo.SetFocus
End Sub
Private Sub OptEmpMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtEmpMesAno_GotFocus()
     If Opcao = "" Then Exit Sub
     If Opcao = "I" then
       If TxtCodigo = "" Then 
            TxtEmpMesAno = MFormat(MVal(PSqlMaxReg("ResumoApuracao","EmpMesAno") + 1), "##-####")
           'TxtEmpMesAno = PSqlRegSeq("ResumoApuracao")
           'TxtEmpMesAno = PSqlCodDisp("ResumoApuracao")
               TxtEmpMesAno.Locked = True
       End If
     Else
       TxtEmpMesAno.Locked = False
     End If
    MensStatusBar "[F1]-Grid"
    TxtEmpMesAno.SelStart = 0
    TxtEmpMesAno.SelLength = Len(TxtEmpMesAno)
    TxtEmpMesAno.BackColor = &H80000016
End Sub
Private Sub TxtEmpMesAno_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyF1 or KeyCode = vbKeyF9 Then
       TxtEmpMesAno = ""
       FocoPoint = True
       FGrid = True
       Set Foco = Me.TxtEmpMesAno
       FrmGridResumoApuracao.Show
   End If
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmpMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
       If TxtEmpMesAno = "" Then 
           Limpa_Campos
           Ativa_Botao
         Exit Sub
       End If
       DescricaoEmpMesAno
   '   DESREMARK QUANDO HOUVER GRID
   '   If Opcao = "A" Then 
   '      CmdXXXXX(0).SetFocus ' 
   '      Exit Sub
   '   Else
          SendKeys "{TAB}"
          Exit Sub
   '   End If
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtEmpMesAno_LostFocus()
    TxtEmpMesAno.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
           Exit Sub
    End If
    If TxtEmpMesAno = "" Then Exit Sub
        TxtEmpMesAno = MFormat(TxtEmpMesAno,"##-####")
    DispLblNavegacao
    SQL = "SELECT EmpMesAno FROM ResumoApuracao WHERE EmpMesAno = " + MSqlSTR(TxtEmpMesAno)
    Set TblResumoApuracao= AbreTabela.SqlSELECT(SQL)
    If Not (TblResumoApuracao.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtEmpMesAno.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then 
           Ler_Tabela
           Gravar.Enabled = True
           Gravar.SetFocus
           Exit Sub
        End If
        If Opcao = "A" Then  Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção"
            TxtEmpMesAno.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtDebito_GotFocus()
    TxtDebito.SelStart = 0
    TxtDebito.SelLength = Len(TxtDebito)
    TxtDebito.BackColor = &H80000016
End Sub
Private Sub TxtDebito_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtDebito_LostFocus()
    TxtDebito.BackColor = &H80000005
    If Len(TxtDebito) <> 0 Then
        TxtDebito = MFormat(TxtDebito,"999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoDocFiscal_GotFocus()
    TxtDebitoDocFiscal.SelStart = 0
    TxtDebitoDocFiscal.SelLength = Len(TxtDebitoDocFiscal)
    TxtDebitoDocFiscal.BackColor = &H80000016
End Sub
Private Sub TxtDebitoDocFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebitoDocFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtDebitoDocFiscal_LostFocus()
    TxtDebitoDocFiscal.BackColor = &H80000005
    If Len(TxtDebitoDocFiscal) <> 0 Then
        TxtDebitoDocFiscal = MFormat(TxtDebitoDocFiscal,"999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoAjuste_GotFocus()
    TxtDebitoAjuste.SelStart = 0
    TxtDebitoAjuste.SelLength = Len(TxtDebitoAjuste)
    TxtDebitoAjuste.BackColor = &H80000016
End Sub
Private Sub TxtDebitoAjuste_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebitoAjuste_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtDebitoAjuste_LostFocus()
    TxtDebitoAjuste.BackColor = &H80000005
    If Len(TxtDebitoAjuste) <> 0 Then
        TxtDebitoAjuste = MFormat(TxtDebitoAjuste,"999999999999#,##")
    End If
End Sub
Private Sub TxtCreditoEstorno_GotFocus()
    TxtCreditoEstorno.SelStart = 0
    TxtCreditoEstorno.SelLength = Len(TxtCreditoEstorno)
    TxtCreditoEstorno.BackColor = &H80000016
End Sub
Private Sub TxtCreditoEstorno_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCreditoEstorno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtCreditoEstorno_LostFocus()
    TxtCreditoEstorno.BackColor = &H80000005
    If Len(TxtCreditoEstorno) <> 0 Then
        TxtCreditoEstorno = MFormat(TxtCreditoEstorno,"999999999999#,##")
    End If
End Sub
Private Sub TxtCredito_GotFocus()
    TxtCredito.SelStart = 0
    TxtCredito.SelLength = Len(TxtCredito)
    TxtCredito.BackColor = &H80000016
End Sub
Private Sub TxtCredito_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCredito_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtCredito_LostFocus()
    TxtCredito.BackColor = &H80000005
    If Len(TxtCredito) <> 0 Then
        TxtCredito = MFormat(TxtCredito,"999999999999#,##")
    End If
End Sub
Private Sub TxtCreditoDocFiscal_GotFocus()
    TxtCreditoDocFiscal.SelStart = 0
    TxtCreditoDocFiscal.SelLength = Len(TxtCreditoDocFiscal)
    TxtCreditoDocFiscal.BackColor = &H80000016
End Sub
Private Sub TxtCreditoDocFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCreditoDocFiscal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtCreditoDocFiscal_LostFocus()
    TxtCreditoDocFiscal.BackColor = &H80000005
    If Len(TxtCreditoDocFiscal) <> 0 Then
        TxtCreditoDocFiscal = MFormat(TxtCreditoDocFiscal,"999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoEstorno_GotFocus()
    TxtDebitoEstorno.SelStart = 0
    TxtDebitoEstorno.SelLength = Len(TxtDebitoEstorno)
    TxtDebitoEstorno.BackColor = &H80000016
End Sub
Private Sub TxtDebitoEstorno_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDebitoEstorno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtDebitoEstorno_LostFocus()
    TxtDebitoEstorno.BackColor = &H80000005
    If Len(TxtDebitoEstorno) <> 0 Then
        TxtDebitoEstorno = MFormat(TxtDebitoEstorno,"999999999999#,##")
    End If
End Sub
Private Sub TxtSaldoAnterior_GotFocus()
    TxtSaldoAnterior.SelStart = 0
    TxtSaldoAnterior.SelLength = Len(TxtSaldoAnterior)
    TxtSaldoAnterior.BackColor = &H80000016
End Sub
Private Sub TxtSaldoAnterior_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSaldoAnterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtSaldoAnterior_LostFocus()
    TxtSaldoAnterior.BackColor = &H80000005
    If Len(TxtSaldoAnterior) <> 0 Then
        TxtSaldoAnterior = MFormat(TxtSaldoAnterior,"999999999999#,##")
    End If
End Sub
Private Sub TxtSaldoDevedor_GotFocus()
    TxtSaldoDevedor.SelStart = 0
    TxtSaldoDevedor.SelLength = Len(TxtSaldoDevedor)
    TxtSaldoDevedor.BackColor = &H80000016
End Sub
Private Sub TxtSaldoDevedor_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSaldoDevedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtSaldoDevedor_LostFocus()
    TxtSaldoDevedor.BackColor = &H80000005
    If Len(TxtSaldoDevedor) <> 0 Then
        TxtSaldoDevedor = MFormat(TxtSaldoDevedor,"999999999999#,##")
    End If
End Sub
Private Sub TxtDeducoes_GotFocus()
    TxtDeducoes.SelStart = 0
    TxtDeducoes.SelLength = Len(TxtDeducoes)
    TxtDeducoes.BackColor = &H80000016
End Sub
Private Sub TxtDeducoes_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDeducoes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtDeducoes_LostFocus()
    TxtDeducoes.BackColor = &H80000005
    If Len(TxtDeducoes) <> 0 Then
        TxtDeducoes = MFormat(TxtDeducoes,"999999999999#,##")
    End If
End Sub
Private Sub TxtIcmsRecolher_GotFocus()
    TxtIcmsRecolher.SelStart = 0
    TxtIcmsRecolher.SelLength = Len(TxtIcmsRecolher)
    TxtIcmsRecolher.BackColor = &H80000016
End Sub
Private Sub TxtIcmsRecolher_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIcmsRecolher_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtIcmsRecolher_LostFocus()
    TxtIcmsRecolher.BackColor = &H80000005
    If Len(TxtIcmsRecolher) <> 0 Then
        TxtIcmsRecolher = MFormat(TxtIcmsRecolher,"999999999999#,##")
    End If
End Sub
Private Sub TxtSaldoCRedor_GotFocus()
    TxtSaldoCRedor.SelStart = 0
    TxtSaldoCRedor.SelLength = Len(TxtSaldoCRedor)
    TxtSaldoCRedor.BackColor = &H80000016
End Sub
Private Sub TxtSaldoCRedor_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtSaldoCRedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtSaldoCRedor_LostFocus()
    TxtSaldoCRedor.BackColor = &H80000005
    If Len(TxtSaldoCRedor) <> 0 Then
        TxtSaldoCRedor = MFormat(TxtSaldoCRedor,"999999999999#,##")
    End If
End Sub
Private Sub TxtValorEsExtra_GotFocus()
    TxtValorEsExtra.SelStart = 0
    TxtValorEsExtra.SelLength = Len(TxtValorEsExtra)
    TxtValorEsExtra.BackColor = &H80000016
End Sub
Private Sub TxtValorEsExtra_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtValorEsExtra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(Ucase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(",") : Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0 : Exit Sub
End Sub
Private Sub TxtValorEsExtra_LostFocus()
    TxtValorEsExtra.BackColor = &H80000005
    If Len(TxtValorEsExtra) <> 0 Then
        TxtValorEsExtra = MFormat(TxtValorEsExtra,"999999999999#,##")
    End If
End Sub
