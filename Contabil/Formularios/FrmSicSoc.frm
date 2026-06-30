VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmSicSoc 
   Caption         =   "Cadastro de Solitação de Compras de  Produtos "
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
   Icon            =   "FrmSicSoc.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6000
      Left            =   60
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin VB.TextBox TxtTabela 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4020
         MaxLength       =   4
         TabIndex        =   4
         Top             =   150
         Width           =   480
      End
      Begin VB.Frame FraPrincipal 
         Height          =   3015
         Left            =   90
         TabIndex        =   36
         Top             =   1920
         Width           =   11115
         Begin VB.CheckBox DuploClick 
            BackColor       =   &H00C0FFC0&
            Caption         =   "Acessar por Digitação de Códigos"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   240
            TabIndex        =   47
            Top             =   2640
            Width           =   3405
         End
         Begin VB.TextBox TxtCodigo 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFC0&
            Height          =   315
            Left            =   9435
            MaxLength       =   13
            TabIndex        =   45
            Top             =   360
            Width           =   1600
         End
         Begin VB.TextBox TxtQuantidade 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   9435
            TabIndex        =   39
            Top             =   960
            Width           =   1600
         End
         Begin VB.ListBox ListaItem 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2040
            Left            =   180
            Sorted          =   -1  'True
            TabIndex        =   38
            ToolTipText     =   "Duplo Click para Alterar a Quantidade"
            Top             =   390
            Width           =   9200
         End
         Begin Threed.SSCommand CmdOkEfetivar 
            Height          =   540
            Left            =   9390
            TabIndex        =   42
            ToolTipText     =   "Efetivar"
            Top             =   2400
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmSicSoc.frx":030A
         End
         Begin Threed.SSCommand CmdImprimir 
            Height          =   540
            Left            =   10530
            TabIndex        =   44
            ToolTipText     =   "Imprimir"
            Top             =   2400
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmSicSoc.frx":0BE4
         End
         Begin Threed.SSCommand CmdAnalisadoOk 
            Height          =   540
            Left            =   9960
            TabIndex        =   43
            ToolTipText     =   "Liberar para Cotação"
            Top             =   2400
            Width           =   540
            _Version        =   65536
            _ExtentX        =   953
            _ExtentY        =   953
            _StockProps     =   78
            AutoSize        =   1
            Picture         =   "FrmSicSoc.frx":0EFE
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   "Redutor ou Ean"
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
            Height          =   210
            Left            =   9435
            TabIndex        =   46
            Top             =   150
            Width           =   1600
         End
         Begin VB.Label LblUnidade 
            Alignment       =   2  'Center
            BackColor       =   &H000000FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "UN"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   48
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   975
            Left            =   9435
            TabIndex        =   41
            Top             =   1380
            Width           =   1600
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   "QUANTIDADE"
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
            Height          =   195
            Left            =   9435
            TabIndex        =   40
            Top             =   780
            Width           =   1605
         End
         Begin VB.Label Label1 
            BackColor       =   &H80000002&
            Caption         =   " DESCRIÇÃO                                   REFER.    CÓDIGO  QUANT."
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   180
            TabIndex        =   37
            Top             =   150
            Width           =   9200
         End
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   2
         Top             =   150
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   28
         Top             =   500
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9900
         MaxLength       =   10
         TabIndex        =   7
         Top             =   150
         Width           =   1230
      End
      Begin VB.TextBox TxtAssociado 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5850
         MaxLength       =   4
         TabIndex        =   9
         Top             =   500
         Width           =   480
      End
      Begin VB.TextBox TxtUsuario 
         Height          =   315
         Left            =   8100
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   31
         Top             =   1230
         Width           =   3075
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   645
         Left            =   1200
         MaxLength       =   255
         TabIndex        =   14
         Top             =   1230
         Width           =   6090
      End
      Begin VB.TextBox TxtLiberadoOk 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   330
         Left            =   10890
         Locked          =   -1  'True
         MaxLength       =   1
         TabIndex        =   16
         Top             =   500
         Width           =   250
      End
      Begin VB.TextBox TxtCotacao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   8100
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   33
         Top             =   1560
         Width           =   1100
      End
      Begin VB.TextBox TxtPedido 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10080
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   35
         Top             =   1550
         Width           =   1100
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   17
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
         TabIndex        =   18
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSoc.frx":1218
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   19
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSoc.frx":196A
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   20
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
         TabIndex        =   21
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSoc.frx":20BC
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   22
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmSicSoc.frx":280E
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   23
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmSicSoc.frx":2F60
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   195
         Left            =   5535
         TabIndex        =   24
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   195
         Left            =   7360
         TabIndex        =   25
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
         Top             =   5460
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
         Left            =   0
         Top             =   5280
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
               Picture         =   "FrmSicSoc.frx":34FA
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":3816
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":3B32
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":3E4E
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":472A
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":4A46
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":4E9A
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":52EE
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmSicSoc.frx":560A
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "TODOS OS DADOS DEVERÃO SER INFORMADOS EM UNIDADE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   330
         Left            =   1400
         TabIndex        =   48
         Top             =   5630
         Width           =   8700
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Atenção  :"
         ForeColor       =   &H000000FF&
         Height          =   210
         Left            =   150
         TabIndex        =   11
         Top             =   870
         Width           =   750
      End
      Begin VB.Label LblTabelaObservacao 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   1200
         TabIndex        =   13
         Top             =   870
         Width           =   9945
      End
      Begin VB.Label LblTabelaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4530
         TabIndex        =   5
         Top             =   150
         Width           =   4515
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Tabela :"
         Height          =   210
         Left            =   3240
         TabIndex        =   3
         Top             =   150
         Width           =   570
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
         Left            =   150
         TabIndex        =   27
         Top             =   500
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1650
         TabIndex        =   29
         Top             =   500
         Width           =   2745
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   9200
         TabIndex        =   6
         Top             =   150
         Width           =   420
      End
      Begin VB.Label LblAssociado 
         AutoSize        =   -1  'True
         Caption         =   "&Associado :"
         Height          =   210
         Left            =   4800
         TabIndex        =   8
         Top             =   500
         Width           =   870
      End
      Begin VB.Label LblAssociadoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   6360
         TabIndex        =   10
         Top             =   500
         Width           =   2685
      End
      Begin VB.Label LblUsuario 
         AutoSize        =   -1  'True
         Caption         =   "&Usuário :"
         Height          =   210
         Left            =   7380
         TabIndex        =   30
         Top             =   1290
         Width           =   645
      End
      Begin VB.Label LblObservacao 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   210
         Left            =   150
         TabIndex        =   12
         Top             =   1200
         Width           =   990
      End
      Begin VB.Label LblLiberadoOk 
         AutoSize        =   -1  'True
         Caption         =   "&Liberar para Cotar :"
         Height          =   210
         Left            =   9195
         TabIndex        =   15
         Top             =   500
         Width           =   1410
      End
      Begin VB.Label LblCotacao 
         AutoSize        =   -1  'True
         Caption         =   "&Cotação :"
         Height          =   210
         Left            =   7380
         TabIndex        =   32
         Top             =   1590
         Width           =   690
      End
      Begin VB.Label LblPedido 
         AutoSize        =   -1  'True
         Caption         =   "&Pedido :"
         Height          =   210
         Left            =   9300
         TabIndex        =   34
         Top             =   1590
         Width           =   570
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   288
      Left            =   0
      TabIndex        =   26
      Top             =   0
      Width           =   11472
      _ExtentX        =   20241
      _ExtentY        =   503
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
Attribute VB_Name = "FrmSicSoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblSicSoc As Recordset
Dim TblSicSocAux As Recordset
Dim Registro As String
Private Sub DuploClick_Click()
    If TxtCodigo.Enabled = False Then Exit Sub
    If DuploClick.Value = 0 Then ListaItem.SetFocus
    If DuploClick.Value = 1 Then TxtCodigo.SetFocus
End Sub
Private Sub Form_Load()
    ServerOk = "OK"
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
    '****************************************************************************************************************************
    'HELP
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
    TxtTabela.Enabled = True
    TxtData.Enabled = True
    TxtAssociado.Enabled = True
    TxtUsuario.Enabled = True
    TxtObservacao.Enabled = True
    TxtLiberadoOk.Enabled = True
    TxtCotacao.Enabled = True
    TxtPedido.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtTabela.Enabled = False
    TxtData.Enabled = False
    TxtAssociado.Enabled = False
    TxtUsuario.Enabled = False
    TxtObservacao.Enabled = False
    TxtLiberadoOk.Enabled = False
    TxtCotacao.Enabled = False
    TxtPedido.Enabled = False
End Sub
Private Sub Ler_Tabela()
    SQL = "SELECT * FROM SicSoc WHERE Registro = " + AspTip + TblSicSoc("Registro") + AspTip
    Set TblSicSocAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblSicSocAux("Registro"))) Then TxtRegistro = Trim(TblSicSocAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblSicSocAux("Empresa"))) Then TxtEmpresa = Trim(TblSicSocAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblSicSocAux("Tabela"))) Then TxtTabela = Trim(TblSicSocAux("Tabela")) Else TxtTabela = ""
    If Not (IsNull(TblSicSocAux("Data"))) Then TxtData = Trim(TblSicSocAux("Data")) Else TxtData = ""
    If Not (IsNull(TblSicSocAux("Associado"))) Then TxtAssociado = Trim(TblSicSocAux("Associado")) Else TxtAssociado = ""
    If Not (IsNull(TblSicSocAux("Usuario"))) Then TxtUsuario = Trim(TblSicSocAux("Usuario")) Else TxtUsuario = ""
    If Not (IsNull(TblSicSocAux("Observacao"))) Then TxtObservacao = Trim(TblSicSocAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblSicSocAux("LiberadoOk"))) Then TxtLiberadoOk = Trim(TblSicSocAux("LiberadoOk")) Else TxtLiberadoOk = ""
    If Not (IsNull(TblSicSocAux("Cotacao"))) Then TxtCotacao = Trim(TblSicSocAux("Cotacao")) Else TxtCotacao = ""
    If Not (IsNull(TblSicSocAux("Pedido"))) Then TxtPedido = Trim(TblSicSocAux("Pedido")) Else TxtPedido = ""
    DescricaoEmpresa
    DescricaoTabela
    DescricaoAssociado
    Registro = TxtRegistro
End Sub
Private Sub CarregaListaItem()
    ListaItem.Clear
    Screen.MousePointer = vbHourglass
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " SicSocItem.Produto AS Produto ," + Chr(13)
    SQL = SQL + " CadProduto.NomeComplementar AS Nome , " + Chr(13)
    SQL = SQL + " CadProduto.Capacidade AS Capacidade , " + Chr(13)
    SQL = SQL + " SicSocItem.Quantidade AS Quantidade " + Chr(13)
    SQL = SQL + " FROM  SicSocItem,CadProduto,SicCotVincItem" + Chr(13)
    SQL = SQL + " WHERE SicCotVincItem.Registro = " + MSqlStr(TxtTabela) + Chr(13)
    SQL = SQL + " AND   SicSocItem.Registro = " + MSqlStr(TxtRegistro) + Chr(13)
    SQL = SQL + " AND   SicSocItem.Produto = CadProduto.Codigo" + Chr(13)
    SQL = SQL + " AND   SicCotVincItem.Produto = CadProduto.Codigo"
    SQL = SQL + " AND   CadProduto.Ativo IS NOT NULL" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaItem.AddItem (" " + Left(TblCons("Nome") + Space(49), 49) + " " + Left(TblCons("Capacidade") + Space(10), 10) + " " + TblCons("Produto") + MFormat(TblCons("Quantidade"), "99999#,#"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    If TxtLiberadoOk <> "X" Then
        '****************************************************************************************************************************
       SQL = "SELECT " + Chr(13)
        SQL = SQL + " SicCotVincItem.Produto AS Produto ," + Chr(13)
        SQL = SQL + " CadProduto.NomeComplementar AS Nome , " + Chr(13)
        SQL = SQL + " CadProduto.Capacidade AS Capacidade " + Chr(13)
        SQL = SQL + " FROM  SicCotVincItem,CadProduto" + Chr(13)
        SQL = SQL + " WHERE SicCotVincItem.Registro = " + MSqlStr(TxtTabela) + Chr(13)
        SQL = SQL + " AND   SicCotVincItem.Produto = CadProduto.Codigo" + Chr(13)
        SQL = SQL + " AND   SicCotVincItem.Produto NOT IN (SELECT Produto FROM SicSocItem WHERE SicSocItem.Registro = " + MSqlStr(TxtRegistro) + ")"
        SQL = SQL + " AND   CadProduto.Ativo IS NOT NULL" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaItem.AddItem (Left(MNull(TblCons("Nome")) + Space(50), 50) + " " + Left(MNull(TblCons("Capacidade")) + Space(10), 10) + " " + MNull(TblCons("Produto")) + "     0,0")
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
    End If
    Screen.MousePointer = 0
    ListaItem.ListIndex = 0
End Sub
Private Sub Gravar_Tabela()
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela": CpoTxt(NCpo) = TxtTabela: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = TxtAssociado: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Usuario": CpoTxt(NCpo) = TxtUsuario: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "LiberadoOk": CpoTxt(NCpo) = TxtLiberadoOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cotacao": CpoTxt(NCpo) = TxtCotacao: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = TxtPedido: CpoMas(NCpo) = "##########"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM SicSocItem WHERE Registro=" + MSqlStr(TxtRegistro)
        AbreTabela.SqlSELECT (SQL)
        On Error GoTo Integridade
        SQL = "DELETE FROM SicSoc WHERE Registro=" + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    '************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************************
    SQL = "DELETE FROM SicSocItem WHERE Registro=" + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        '***************************************** MULTIUSUARIO *****************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Max(Registro) FROM SicSoc"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRegistro = 0
        If Not (TblCons.EOF) Then MaxRegistro = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM SicSoc WHERE Registro = " + MSqlStr(TxtRegistro)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtRegistro) < Val(MaxRegistro) Then TxtRegistro = MaxRegistro
            TxtRegistro = CStr(Val(TxtRegistro) + 1)
            MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = MascRet
            CpoTxt(1) = TxtRegistro
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO SicSoc(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES (" + Chr(13)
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
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE SicSoc SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Registro=" + AspTip + Registro + AspTip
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
    If Opcao <> "E" Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        For A = 0 To ListaItem.ListCount
            Produto = Mid(ListaItem.List(A), 63, 7)
            Quantidade = Mid(ListaItem.List(A), 70, 8)
            If MVal(Quantidade) <> 0 Then
                '************************************************************************************************************************
                SQL = "INSERT INTO SicSocItem (Registro,Produto,Quantidade) VALUES ("
                SQL = SQL + MSqlStr(TxtRegistro) + ","
                SQL = SQL + MSqlStr(Produto) + ","
                SQL = SQL + MSqlNum(Quantidade) + ")"
                AbreTabela.SqlSELECT (SQL)
            End If
        Next A
        '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtTabela = ""
    TxtData = ""
    TxtAssociado = ""
    TxtUsuario = ""
    TxtObservacao = ""
    TxtLiberadoOk = ""
    TxtCotacao = ""
    TxtPedido = ""
    TxtCodigo = ""
    LblEmpresaDescricao.Caption = ""
    LblAssociadoDescricao.Caption = ""
    
    LblTabelaDescricao.Caption = ""
    LblTabelaObservacao.Caption = ""
    
    FocoPoint = False
    ListaItem.Clear
    TxtQuantidade = ""
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    Dim Controle As Control
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + "  TABLE_NAME = " + AspTip + UCase("SicSoc") + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER =" + AspTip + UCase(CaminhoOracle) + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " NULLABLE = " + AspTip + "N" + AspTip + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            For Each Controle In Me
                If TypeOf Controle Is TextBox Then
                    If UCase(Controle.Name) = UCase("Txt" + TblCons("Coluna")) Then
                        If Controle = "" Then Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                    End If
                End If
            Next
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
     If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
     If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
     If TxtData = "" Then TxtData.SetFocus: Exit Sub
     If TxtAssociado = "" Then TxtAssociado.SetFocus: Exit Sub
     If TxtUsuario = "" Then TxtUsuario.SetFocus: Exit Sub
    'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
    'If TxtLiberadoOk  = "" Then TxtLiberadoOk.SetFocus : Exit Sub
    'If TxtCotacao  = "" Then TxtCotacao.SetFocus : Exit Sub
    'If TxtPedido  = "" Then TxtPedido.SetFocus : Exit Sub
    '****************************************************************************************************************************
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    '****************************************************************************************************************************
    TxtCodigo.Enabled = False
    TxtQuantidade.Enabled = False
    '****************************************************************************************************************************
    If Button.Key = "CmdIncluir" Then
        '****************************************************************************************************************************
        TxtCodigo.Enabled = True
        TxtQuantidade.Enabled = True
        '****************************************************************************************************************************
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        '****************************************************************************************************************************
        TxtCodigo.Enabled = True
        TxtQuantidade.Enabled = True
        '****************************************************************************************************************************
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtRegistro.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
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
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptRegistro.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmSicSocRel.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridSicSoc.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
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
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM SicSoc WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblSicSoc = AbreTabela.SqlSELECT(SQL)
            If Not (TblSicSoc.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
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
Private Sub CmdImprimir_Click()
    If TxtRegistro = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    '************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".SicSocRel"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".SicSocRel AS SELECT * FROM SicSoc WHERE Registro = " + MSqlStr(TxtRegistro)
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "SicSocRel.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Solicitacao de Compras"
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdAnalisadoOk_Click()
    If TxtRegistro = "" Then Exit Sub
    Msg = MsgBox("Deseja liberar agora  para cotação ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        TxtLiberadoOk = "X"
    End If
    Botao_Gravar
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
    TblSicSoc.MoveFirst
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
    If TblSicSoc.BOF Then Exit Sub
    TblSicSoc.MovePrevious
    If TblSicSoc.BOF Then Exit Sub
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
    If TblSicSoc.EOF Then Exit Sub
    TblSicSoc.MoveNext
    If TblSicSoc.EOF Then Exit Sub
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
    TblSicSoc.MoveLast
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
    Navega.SelStart = TblSicSoc.AbsolutePosition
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
    TblSicSoc.MoveFirst
    TblSicSoc.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM SicSoc"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM SicSoc "
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Registro"
    Set TblSicSoc = AbreTabela.SqlSELECT(SQL)
    TblSicSoc.MoveFirst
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
    SQL = "SELECT Count(*) FROM SicSoc"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM SicSoc "
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " ORDER BY Empresa"
    Set TblSicSoc = AbreTabela.SqlSELECT(SQL)
    TblSicSoc.MoveFirst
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
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        SQL = "SELECT Max(SicSoc.Registro) AS Registro FROM SicSoc"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblSicSoc = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblSicSoc("Registro")) Then
            TxtRegistro = "1"
        Else
            TxtRegistro = CStr(Val(TblSicSoc("Registro")) + 1)
        End If
        MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    Else
        SQL = "SELECT Max(SicSoc.Registro) AS Registro FROM SicSoc"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblSicSoc = AbreTabela.SqlSELECT(SQL)
        TxtRegistro = MNull(TblSicSoc("Registro"))
    End If
    Set TblSicSoc = Nothing
    MensStatusBar "[F1]-Grid"
    TxtRegistro.SelStart = 0
    TxtRegistro.SelLength = Len(TxtRegistro)
    TxtRegistro.BackColor = &H80000016
End Sub
Private Sub TxtRegistro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistro
        FrmGridSicSoc.Show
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
        If Opcao = "I" Then
            SendKeys "{TAB}"
        Else
            If Opcao = "A" Then
                If DuploClick.Value = 0 Then ListaItem.SetFocus
                If DuploClick.Value = 1 Then TxtCodigo.SetFocus
            Else
                SendKeys "{TAB}"
            End If
        End If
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
    If TxtRegistro = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRegistro = "" Then Exit Sub
    MascTip = "##########": MascCpo = TxtRegistro: Mascara: TxtRegistro = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtUsuario = "" Then TxtUsuario = UsuarioOracle
    CmdOkEfetivar.Visible = True
    If TxtLiberadoOk = "X" Then
        CmdAnalisadoOk.Visible = False
    Else
        CmdAnalisadoOk.Visible = True
    End If
    CmdImprimir.Visible = True
    SQL = "SELECT Registro,Cotacao,LiberadoOK FROM SicSoc WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblSicSoc = AbreTabela.SqlSELECT(SQL)
    If Not (TblSicSoc.EOF) Then
        If Opcao <> "V" Or Opcao = "C" Then
            If Not IsNull(TblSicSoc("Cotacao")) Then
                Ler_Tabela
                MsgBox "Já em processo de Cotação" + Chr(13) + Chr(13) + "IMPOSSÍVEL MANUTENÇÃO ...", vbExclamation, "Atenção !!!"
                Limpa_Campos
                TxtRegistro.SetFocus
                Exit Sub
            End If
        End If
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtRegistro.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Or Opcao = "E" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Then
           If Not IsNull(TblSicSoc("LiberadoOK")) Then
              MsgBox "Já Liberado para Cotação - Faça outra Solicitação", vbExclamation, "Atenção !!!"
              Limpa_Campos
              TxtRegistro.SetFocus
              Exit Sub
           End If
        End If
        If Opcao = "A" Then Ler_Tabela
        If Opcao = "A" Then
           ListaItem.SetFocus
        Else
            CmdOkEfetivar.SetFocus
        End If
     Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
            TxtRegistro.SetFocus
            Exit Sub
        End If
        TxtTabela.SetFocus
    End If
End Sub
Private Sub TxtTabela_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTabela.SelStart = 0
    TxtTabela.SelLength = Len(TxtTabela)
    TxtTabela.BackColor = &H80000016
End Sub
Private Sub TxtTabela_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTabela = ""
        FocoPoint = True
        Set Foco = Me.TxtTabela
        FrmGridSicCotVinc.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTabela_KeyPress(KeyAscii As Integer)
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
        MascTip = "###": MascCpo = TxtTabela: Mascara: TxtTabela = MascRet
        DescricaoTabela
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTabela_LostFocus()
    TxtTabela.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTabela) <> 0 Then
        MascTip = "###": MascCpo = TxtTabela: Mascara: TxtTabela = MascRet
    End If
End Sub
Private Sub DescricaoTabela()
    If TxtTabela = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM SicCotVinc WHERE Registro = " + MSqlStr(TxtTabela)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTabelaDescricao.Caption = TblCons("Descricao")
        LblTabelaObservacao.Caption = TblCons("Observacao")
        CarregaListaItem
        DoEvents
    Else
        LblTabelaDescricao.Caption = ""
        LblTabelaObservacao.Caption = ""
        If TxtTabela <> "" Then
            MsgBox "Tabela Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTabela.SetFocus
            Set TblCons = Nothing
            TxtTabela.SelStart = 0
            TxtTabela.SelLength = Len(TxtTabela)
            Exit Sub
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEmpresa_GotFocus()
    If TxtRegistro <> "" And TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa")
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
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
    If TxtEmpresa = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TxtEmpresa + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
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
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub TxtAssociado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAssociado.SelStart = 0
    TxtAssociado.SelLength = Len(TxtAssociado)
    TxtAssociado.BackColor = &H80000016
End Sub
Private Sub TxtAssociado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAssociado = ""
        FocoPoint = True
        Set Foco = Me.TxtAssociado
        FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAssociado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAssociado_LostFocus()
    TxtAssociado.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAssociado) <> 0 Then
        MascTip = "####": MascCpo = TxtAssociado: Mascara: TxtAssociado = MascRet
        DescricaoAssociado
    End If
End Sub
Private Sub DescricaoAssociado()
    If TxtAssociado = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadAssociado WHERE Codigo = " + AspTip + TxtAssociado + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAssociadoDescricao.Caption = TblCons("Nome")
    Else
        LblAssociadoDescricao.Caption = ""
        If TxtAssociado <> "" Then
            MsgBox "Associado Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtAssociado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtUsuario_GotFocus()
    TxtUsuario.SelStart = 0
    TxtUsuario.SelLength = Len(TxtUsuario)
    TxtUsuario.BackColor = &H80000016
End Sub
Private Sub TxtUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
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
Private Sub TxtUsuario_LostFocus()
    TxtUsuario.BackColor = &H80000005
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
    If KeyAscii = 13 Then KeyAscii = 0: ListaItem.SetFocus: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtLiberadoOk_DblClick()
   ' If Trim(TxtLiberadoOk) = "" Then TxtLiberadoOk = "X": SendKeys "{TAB}": Exit Sub
   ' If Trim(TxtLiberadoOk) = "X" Then TxtLiberadoOk = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtLiberadoOk_GotFocus()
    TxtLiberadoOk.SelStart = 0
    TxtLiberadoOk.SelLength = Len(TxtLiberadoOk)
    TxtLiberadoOk.BackColor = &H80000016
End Sub
Private Sub TxtLiberadoOk_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLiberadoOk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii <> Asc("0") Then TxtLiberadoOk_DblClick: KeyAscii = 0: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLiberadoOk_LostFocus()
    TxtLiberadoOk.BackColor = &H80000005
End Sub
Private Sub TxtCotacao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCotacao.SelStart = 0
    TxtCotacao.SelLength = Len(TxtCotacao)
    TxtCotacao.BackColor = &H80000016
End Sub
Private Sub TxtCotacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCotacao = ""
        FocoPoint = True
        Set Foco = Me.TxtCotacao
        FrmGridCotacao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCotacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCotacao_LostFocus()
    TxtCotacao.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCotacao) <> 0 Then
        MascTip = "##########": MascCpo = TxtCotacao: Mascara: TxtCotacao = MascRet
    End If
End Sub
Private Sub TxtPedido_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtPedido.SelStart = 0
    TxtPedido.SelLength = Len(TxtPedido)
    TxtPedido.BackColor = &H80000016
End Sub
Private Sub TxtPedido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtPedido = ""
        FocoPoint = True
        Set Foco = Me.TxtPedido
        FrmGridPedido.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPedido_KeyPress(KeyAscii As Integer)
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
Private Sub TxtPedido_LostFocus()
    TxtPedido.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtPedido) <> 0 Then
        MascTip = "##########": MascCpo = TxtPedido: Mascara: TxtPedido = MascRet
    End If
End Sub
Private Sub TxtQuantidade_GotFocus()
    TxtQuantidade.SelStart = 0
    TxtQuantidade.SelLength = Len(TxtQuantidade)
    TxtQuantidade.BackColor = &H80000016
End Sub
Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: AjustaLista: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtQuantidade_LostFocus()
    TxtQuantidade.BackColor = &H80000005
    If Len(TxtQuantidade) <> 0 Then
        MascTip = "99999#,#": MascCpo = TxtQuantidade: Mascara: TxtQuantidade = MascRet
    End If
End Sub
Private Sub ListaItem_Click()
    Lista = ListaItem.List(ListaItem.ListIndex)
    Produto = Mid(Lista, 63, 7)
    If Produto = "" Then Exit Sub
    TxtQuantidade = Mid(Lista, 70, 8)
    TxtCodigo = Produto
    DoEvents
    SQL = "SELECT ConversorUnidade FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblUnidade = TblCons("ConversorUnidade")
    Set TblCons = Nothing
End Sub
Private Sub ListaItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then
        On Error Resume Next
        TxtQuantidade.SetFocus
    End If
End Sub
Private Sub ListaItem_DblClick()
    On Error Resume Next
    TxtQuantidade.SetFocus
End Sub
Private Sub TxtCodigo_GotFocus()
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
        FrmGridCadProduto.Show
    End If
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtCodigo <> "" Then
            TxtQuantidade.SetFocus
        Else
            CmdOkEfetivar.SetFocus
        End If
    End If
End Sub
Private Sub TxtCodigo_LostFocus()
    MensStatusBar ""
    TxtCodigo.BackColor = &H80000005
    If Len(TxtCodigo) <> 0 Then
        Codigo = PFormat(TxtCodigo, "#####-#")
        Ean = PFormat(TxtCodigo, "#############")
    
        SQL = "SELECT Codigo,SUBSTR(NomeComplementar,1,40) AS Nome  FROM CadProduto" + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        If Left(Ean, 6) = "000000" Then
             SQL = SQL + " Codigo = " + AspTip + Codigo + AspTip
        Else
            SQL = SQL + " Ean = " + AspTip + Ean + AspTip
            SQL = SQL + " OR " + Chr(13)
            SQL = SQL + " Ean13 = " + AspTip + Ean + AspTip
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtCodigo = TblCons("Codigo")
        Else
            MsgBox "Não Cadastrado", vbExclamation, "Atenção  !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
        Set TblCons = Nothing
        For A = 0 To ListaItem.ListCount - 1
            If Mid(ListaItem.List(A), 63, 7) = TxtCodigo Then
                ListaItem.ListIndex = A
                Lista = ListaItem.List(A)
                Produto = Mid(Lista, 63, 7)
                TxtQuantidade = Mid(Lista, 70, 8)
                If Produto = "" Then Exit Sub
                DoEvents
                SQL = "SELECT ConversorUnidade FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                LblUnidade = TblCons("ConversorUnidade")
                Set TblCons = Nothing
                TxtQuantidade.SetFocus
                DoEvents
                Exit Sub
            End If
        Next A
        MsgBox "Não Cadastrado na Lista", vbExclamation, "Atenção  !!!"
        TxtCodigo.SetFocus
    End If
End Sub
Private Sub AjustaLista()
    If ListaItem.ListIndex < 0 Then ListaItem.ListIndex = 0
    Lpos = ListaItem.ListIndex
    MascTip = "99999#,#": MascCpo = TxtQuantidade: Mascara: TxtQuantidade = MascRet
    Lista = ListaItem.List(ListaItem.ListIndex)
    Descricao = Left(Trim(Left(Lista, 51)) + Space(51), 51)
    Complemento = Mid(Lista, 52, 18)
    ListaItem.RemoveItem (ListaItem.ListIndex)
    If MVal(TxtQuantidade) <> 0 Then
        Descricao = " " + Left(Descricao, 50)
    End If
    ListaItem.AddItem (Descricao + Complemento + TxtQuantidade)
    Lpos = Lpos + 1
    If Lpos > ListaItem.ListCount - 1 Then Lpos = ListaItem.ListCount - 1
    ListaItem.ListIndex = Lpos
    ListaItem_Click
    If DuploClick.Value = 0 Then ListaItem.SetFocus
    If DuploClick.Value = 1 Then TxtCodigo.SetFocus
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
