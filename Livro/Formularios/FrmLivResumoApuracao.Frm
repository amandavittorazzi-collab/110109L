VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form FrmLivResumoApuracao 
   Caption         =   "Cadastro do Resumo de Apurações"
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
   Icon            =   "FrmLivResumoApuracao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtDebitoVenc 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7980
         MaxLength       =   16
         TabIndex        =   35
         Top             =   2520
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.TextBox TxtIcmsVenc 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7950
         MaxLength       =   16
         TabIndex        =   39
         Top             =   3195
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.TextBox TxtDebitoReceita 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9270
         MaxLength       =   16
         TabIndex        =   36
         Top             =   2520
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.TextBox TxtIcmsReceita 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9300
         MaxLength       =   16
         TabIndex        =   40
         Top             =   3195
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.TextBox TxtIcmsObrig 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7200
         MaxLength       =   3
         TabIndex        =   38
         Top             =   3180
         Visible         =   0   'False
         Width           =   540
      End
      Begin VB.TextBox TxtDebitoObrig 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7200
         MaxLength       =   3
         TabIndex        =   34
         Top             =   2520
         Visible         =   0   'False
         Width           =   540
      End
      Begin VB.TextBox TxtCreditoAjuste 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   15
         Top             =   3180
         Width           =   1500
      End
      Begin VB.TextBox TxtDebitoEspecial 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5600
         MaxLength       =   16
         TabIndex        =   33
         Top             =   2535
         Width           =   1500
      End
      Begin VB.TextBox TxtEmpMesAno 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1650
         MaxLength       =   7
         TabIndex        =   2
         Top             =   180
         Width           =   840
      End
      Begin VB.TextBox TxtDebito 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   4
         Top             =   495
         Width           =   1500
      End
      Begin VB.TextBox TxtDebitoDocFiscal 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   6
         Top             =   825
         Width           =   1500
      End
      Begin VB.TextBox TxtDebitoAjuste 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   8
         Top             =   1140
         Width           =   1500
      End
      Begin VB.TextBox TxtCreditoEstorno 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   17
         Top             =   3495
         Width           =   1500
      End
      Begin VB.TextBox TxtCredito 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   11
         Top             =   2535
         Width           =   1500
      End
      Begin VB.TextBox TxtCreditoDocFiscal 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   13
         Top             =   2865
         Width           =   1500
      End
      Begin VB.TextBox TxtDebitoEstorno 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1650
         MaxLength       =   16
         TabIndex        =   10
         Top             =   1455
         Width           =   1500
      End
      Begin VB.TextBox TxtSaldoAnterior 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5600
         MaxLength       =   16
         TabIndex        =   19
         Top             =   180
         Width           =   1500
      End
      Begin VB.TextBox TxtSaldoDevedor 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5600
         MaxLength       =   16
         TabIndex        =   21
         Top             =   495
         Width           =   1500
      End
      Begin VB.TextBox TxtDeducoes 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5600
         MaxLength       =   16
         TabIndex        =   23
         Top             =   825
         Width           =   1500
      End
      Begin VB.TextBox TxtIcmsRecolher 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5600
         MaxLength       =   16
         TabIndex        =   37
         Top             =   3180
         Width           =   1500
      End
      Begin VB.TextBox TxtSaldocredor 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5600
         MaxLength       =   16
         TabIndex        =   25
         Top             =   1140
         Width           =   1500
      End
      Begin VB.TextBox TxtValoresextra 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5600
         MaxLength       =   16
         TabIndex        =   28
         Top             =   1455
         Width           =   1500
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   41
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
         TabIndex        =   42
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivResumoApuracao.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   43
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivResumoApuracao.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   44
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
         TabIndex        =   45
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivResumoApuracao.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   46
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivResumoApuracao.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   47
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivResumoApuracao.frx":2052
      End
      Begin VB.OptionButton OptEmpmesano 
         Caption         =   "Empmesano"
         Height          =   315
         Left            =   5535
         TabIndex        =   48
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   315
         Left            =   7360
         TabIndex        =   49
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   90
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
         Left            =   10650
         Top             =   5370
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
               Picture         =   "FrmLivResumoApuracao.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivResumoApuracao.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   51
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivResumoApuracao.frx":4A16
      End
      Begin Threed.SSCommand CmdImportar 
         Height          =   300
         Left            =   2520
         TabIndex        =   52
         ToolTipText     =   "Carregar Informações do Mês de Referência"
         Top             =   180
         Width           =   990
         _Version        =   65536
         _ExtentX        =   1746
         _ExtentY        =   529
         _StockProps     =   78
         BevelWidth      =   1
         AutoSize        =   1
         Picture         =   "FrmLivResumoApuracao.frx":52F0
      End
      Begin VB.Label LblReceita 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Cod. Receita "
         Height          =   210
         Left            =   9460
         TabIndex        =   31
         Top             =   2280
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.Label LblObrig 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Obrig"
         Height          =   210
         Left            =   7305
         TabIndex        =   29
         Top             =   2280
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Label LblVencimento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Vencimento"
         Height          =   315
         Left            =   8040
         TabIndex        =   30
         Top             =   2280
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Label LblCreditoAjuste 
         AutoSize        =   -1  'True
         Caption         =   "&Credito Ajuste :"
         Height          =   210
         Left            =   180
         TabIndex        =   54
         Top             =   3180
         Width           =   1110
      End
      Begin VB.Label LblNavegacao 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   300
         Left            =   45
         TabIndex        =   53
         Top             =   4680
         Width           =   10575
      End
      Begin VB.Label LblDebitoEspecial 
         AutoSize        =   -1  'True
         Caption         =   "&Debito Especial :"
         Height          =   210
         Left            =   4275
         TabIndex        =   32
         Top             =   2535
         Width           =   1185
      End
      Begin VB.Label LblEmpmesano 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa-Mes Ano :"
         Height          =   210
         Left            =   200
         TabIndex        =   1
         Top             =   210
         Width           =   1425
      End
      Begin VB.Label LblDebito 
         AutoSize        =   -1  'True
         Caption         =   "&Debito :"
         Height          =   210
         Left            =   200
         TabIndex        =   3
         Top             =   495
         Width           =   540
      End
      Begin VB.Label LblDebitodocfiscal 
         AutoSize        =   -1  'True
         Caption         =   "&Debito Doc Fiscal :"
         Height          =   210
         Left            =   195
         TabIndex        =   5
         Top             =   825
         Width           =   1335
      End
      Begin VB.Label LblDebitoajuste 
         AutoSize        =   -1  'True
         Caption         =   "&Debito Ajuste :"
         Height          =   210
         Left            =   195
         TabIndex        =   7
         Top             =   1140
         Width           =   1050
      End
      Begin VB.Label LblCreditoestorno 
         AutoSize        =   -1  'True
         Caption         =   "&Credito Estorno :"
         Height          =   210
         Left            =   180
         TabIndex        =   9
         Top             =   3495
         Width           =   1200
      End
      Begin VB.Label LblCredito 
         AutoSize        =   -1  'True
         Caption         =   "&Credito :"
         Height          =   210
         Left            =   180
         TabIndex        =   12
         Top             =   2535
         Width           =   600
      End
      Begin VB.Label LblCreditodocfiscal 
         AutoSize        =   -1  'True
         Caption         =   "&Credito Doc Fiscal :"
         Height          =   210
         Left            =   180
         TabIndex        =   14
         Top             =   2865
         Width           =   1395
      End
      Begin VB.Label LblDebitoestorno 
         AutoSize        =   -1  'True
         Caption         =   "&Debito Estorno :"
         Height          =   210
         Left            =   195
         TabIndex        =   16
         Top             =   1455
         Width           =   1140
      End
      Begin VB.Label LblSaldoanterior 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Anterior :"
         Height          =   210
         Left            =   4275
         TabIndex        =   18
         Top             =   180
         Width           =   1125
      End
      Begin VB.Label LblSaldodevedor 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Devedor :"
         Height          =   210
         Left            =   4275
         TabIndex        =   20
         Top             =   495
         Width           =   1155
      End
      Begin VB.Label LblDeducoes 
         AutoSize        =   -1  'True
         Caption         =   "&Deducoes :"
         Height          =   210
         Left            =   4275
         TabIndex        =   22
         Top             =   825
         Width           =   825
      End
      Begin VB.Label LblIcmsrecolher 
         AutoSize        =   -1  'True
         Caption         =   "&Icms Recolher :"
         Height          =   210
         Left            =   4275
         TabIndex        =   24
         Top             =   3180
         Width           =   1110
      End
      Begin VB.Label LblSaldocredor 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Credor :"
         Height          =   210
         Left            =   4275
         TabIndex        =   26
         Top             =   1140
         Width           =   1035
      End
      Begin VB.Label LblValoresextra 
         AutoSize        =   -1  'True
         Caption         =   "&Valores Extra :"
         Height          =   210
         Left            =   4275
         TabIndex        =   27
         Top             =   1455
         Width           =   1080
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   50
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
            Object.Visible         =   0   'False
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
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
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "Obrig"
      Height          =   210
      Left            =   0
      TabIndex        =   56
      Top             =   0
      Width           =   405
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "Vencimento"
      Height          =   315
      Left            =   0
      TabIndex        =   55
      Top             =   0
      Width           =   1140
   End
End
Attribute VB_Name = "FrmLivResumoApuracao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivResumoApuracao As Recordset
Dim TblLivResumoApuracaoAux As Recordset
Dim EmpMesAno As String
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
    '****************************************************************************************************************************
    '                    HELP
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
    OptEmpMesAno.Visible = False
    OptNome.Visible = False
    OptEmpMesAno.Value = False
    OptNome.Value = False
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
    TxtEmpMesAno.Enabled = True
    TxtDebito.Enabled = True
    TxtDebitoDocFiscal.Enabled = True
    TxtDebitoAjuste.Enabled = True
    TxtDebitoEspecial.Enabled = True
    TxtCreditoEstorno.Enabled = True
    TxtCredito.Enabled = True
    TxtCreditoDocFiscal.Enabled = True
    TxtCreditoAjuste.Enabled = True
    TxtDebitoEstorno.Enabled = True
    TxtSaldoAnterior.Enabled = True
    TxtSaldoDevedor.Enabled = True
    TxtDeducoes.Enabled = True
    TxtIcmsRecolher.Enabled = True
    TxtSaldoCredor.Enabled = True
    TxtValoresextra.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpMesAno.Enabled = False
    TxtDebito.Enabled = False
    TxtDebitoDocFiscal.Enabled = False
    TxtDebitoAjuste.Enabled = False
    TxtCreditoAjuste.Enabled = False
    TxtDebitoEspecial.Enabled = False
    TxtCreditoEstorno.Enabled = False
    TxtCredito.Enabled = False
    TxtCreditoDocFiscal.Enabled = False
    TxtDebitoEstorno.Enabled = False
    TxtSaldoAnterior.Enabled = False
    TxtSaldoDevedor.Enabled = False
    TxtDeducoes.Enabled = False
    TxtIcmsRecolher.Enabled = False
    TxtSaldoCredor.Enabled = False
    TxtValoresextra.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivResumoApuracao.EOF Or TblLivResumoApuracao.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivResumoApuracao WHERE EmpMesAno = " + MSqlStr(TblLivResumoApuracao("EmpMesAno"))
    Set TblLivResumoApuracaoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivResumoApuracaoAux("EmpMesAno"))) Then TxtEmpMesAno = Trim(TblLivResumoApuracaoAux("EmpMesAno")) Else TxtEmpMesAno = ""
    If Not (IsNull(TblLivResumoApuracaoAux("Debito"))) Then TxtDebito = MFormat(TblLivResumoApuracaoAux("Debito"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Debitodocfiscal"))) Then TxtDebitoDocFiscal = MFormat(TblLivResumoApuracaoAux("Debitodocfiscal"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Debitoajuste"))) Then TxtDebitoAjuste = MFormat(TblLivResumoApuracaoAux("Debitoajuste"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("DebitoEspecial"))) Then TxtDebitoEspecial = MFormat(TblLivResumoApuracaoAux("DebitoEspecial"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("DebitoObrig"))) Then TxtDebitoObrig = MFormat(TblLivResumoApuracaoAux("DebitoObrig"), "###")
    If Not (IsNull(TblLivResumoApuracaoAux("DebitoVenc"))) Then TxtDebitoVenc = MFormat(TblLivResumoApuracaoAux("DebitoVenc"), "##/##/####")
    If Not (IsNull(TblLivResumoApuracaoAux("DebitoReceita"))) Then TxtDebitoReceita = TblLivResumoApuracaoAux("DebitoReceita")
    If Not (IsNull(TblLivResumoApuracaoAux("Creditoestorno"))) Then TxtCreditoEstorno = MFormat(TblLivResumoApuracaoAux("Creditoestorno"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Credito"))) Then TxtCredito = MFormat(TblLivResumoApuracaoAux("Credito"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Creditodocfiscal"))) Then TxtCreditoDocFiscal = MFormat(TblLivResumoApuracaoAux("Creditodocfiscal"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("CreditoAjuste"))) Then TxtCreditoAjuste = MFormat(TblLivResumoApuracaoAux("CreditoAjuste"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Debitoestorno"))) Then TxtDebitoEstorno = MFormat(TblLivResumoApuracaoAux("Debitoestorno"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Saldoanterior"))) Then TxtSaldoAnterior = MFormat(TblLivResumoApuracaoAux("Saldoanterior"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Saldodevedor"))) Then TxtSaldoDevedor = MFormat(TblLivResumoApuracaoAux("Saldodevedor"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Deducoes"))) Then TxtDeducoes = MFormat(TblLivResumoApuracaoAux("Deducoes"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Icmsrecolher"))) Then TxtIcmsRecolher = MFormat(TblLivResumoApuracaoAux("Icmsrecolher"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("IcmsObrig"))) Then TxtIcmsObrig = MFormat(TblLivResumoApuracaoAux("IcmsObrig"), "###")
    If Not (IsNull(TblLivResumoApuracaoAux("IcmsVenc"))) Then TxtIcmsVenc = MFormat(TblLivResumoApuracaoAux("IcmsVenc"), "##/##/####")
    If Not (IsNull(TblLivResumoApuracaoAux("IcmsReceita"))) Then TxtIcmsReceita = MFormat(TblLivResumoApuracaoAux("IcmsReceita"), "9999##-#")
    If Not (IsNull(TblLivResumoApuracaoAux("Saldocredor"))) Then TxtSaldoCredor = MFormat(TblLivResumoApuracaoAux("Saldocredor"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoAux("Valoresextra"))) Then TxtValoresextra = MFormat(TblLivResumoApuracaoAux("Valoresextra"), "999999999999#,##")
    EmpMesAno = TxtEmpMesAno
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtEmpMesAno <> "" Then
        LblNavegacao = TxtEmpMesAno + " " + TxtNome
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtEmpMesAno = "" Then Exit Sub
    If TxtIcmsRecolher.Text <> "" And TxtIcmsObrig.Text = "" Then Exit Sub
    If TxtDebitoEspecial.Text <> "" And TxtDebitoObrig.Text = "" Then Exit Sub
    Botao_Gravar
    ' If Opcao = "I" Or Opcao = "A" Then
    '    Gravar_Tabela
    ' End If
    'If Opcao = "I" Then
    '    Opcao = "A"
    '    Gravar.Caption = "&Alterar"
    'End If
End Sub
Private Sub CmdImportar_Click()
    If TxtEmpMesAno = "" Then Exit Sub
    '****************************************************************************************************************************************************
    Empresa = Left(TxtEmpMesAno, 2)
    Data = Right(TxtEmpMesAno, 4)
    '****************************************************************************************************************************************************
    SQL = " SELECT * FROM LivSaldoApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Data)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Debito# = MVal(TblCons("TotalDebito"))
        DebitoDocFiscal# = 0
        DebitoAjuste# = MVal(TblCons("OutrosDebitosTot"))
        DebitoEspecial# = MVal(TblCons("DebitosEspeciaisTot"))
        CreditoEstorno# = MVal(TblCons("EstornoCreditosTot"))
        Credito# = MVal(TblCons("TotalCredito"))
        CreditoDocFiscal# = 0
        CreditoAjuste# = MVal(TblCons("OutrosCreditosTot"))
        DebitoEstorno# = MVal(TblCons("EstornoDebitosTot"))
        SaldoAnterior# = MVal(TblCons("SaldoCredorAnt"))
        SaldoDevedor# = MVal(TblCons("SaldoDevedor"))
        Deducoes# = 0
        IcmsRecolher# = MVal(TblCons("SaldoDevedor")) + DebitoEspecial#
        SaldoCredor# = MVal(TblCons("SaldoCredor"))
        ValoresExtra# = 0
    Else
        Debito# = 0
        DebitoDocFiscal# = 0
        DebitoAjuste# = 0
        DebitoEspecial# = 0
        CreditoEstorno# = 0
        Credito# = 0
        CreditoDocFiscal# = 0
        CreditoAjuste# = 0
        DebitoEstorno# = 0
        SaldoAnterior# = 0
        SaldoDevedor# = 0
        Deducoes# = 0
        IcmsRecolher# = 0
        SaldoCredor# = 0
        ValoresExtra# = 0
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************************************
    '****************************************************************************************************************************************************
    TxtDebito = PFormat(Debito#, "999999999#,##")
    TxtDebitoDocFiscal = PFormat(DebitoDocFiscal#, "999999999#,##")
    TxtDebitoAjuste = PFormat(DebitoAjuste#, "999999999#,##")
    TxtDebitoEspecial = PFormat(DebitoEspecial#, "999999999#,##")
    TxtCreditoEstorno = PFormat(CreditoEstorno#, "999999999#,##")
    TxtCredito = PFormat(Credito#, "999999999#,##")
    TxtCreditoDocFiscal = PFormat(CreditoDocFiscal, "999999999#,##")
    TxtCreditoAjuste = PFormat(CreditoAjuste#, "999999999#,##")
    TxtDebitoEstorno = PFormat(DebitoEstorno#, "999999999#,##")
    TxtSaldoAnterior = PFormat(SaldoAnterior#, "999999999#,##")
    TxtSaldoDevedor = PFormat(SaldoDevedor#, "999999999#,##")
    TxtDeducoes = PFormat(Deducoes#, "999999999#,##")
    TxtIcmsRecolher = PFormat(IcmsRecolher#, "999999999#,##")
    TxtSaldoCredor = PFormat(SaldoCredor#, "999999999#,##")
    TxtValoresextra = PFormat(ValoresExtra#, "999999999#,##")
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
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpMesAno": CpoTxt(NCpo) = TxtEmpMesAno: CpoMas(NCpo) = "##-####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debito": CpoTxt(NCpo) = TxtDebito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoDocFiscal": CpoTxt(NCpo) = TxtDebitoDocFiscal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoAjuste": CpoTxt(NCpo) = TxtDebitoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoEspecial": CpoTxt(NCpo) = TxtDebitoEspecial: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoObrig": CpoTxt(NCpo) = TxtDebitoObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoVenc": CpoTxt(NCpo) = TxtDebitoVenc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoReceita": CpoTxt(NCpo) = TxtDebitoReceita: CpoMas(NCpo) = "9999##-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoEstorno": CpoTxt(NCpo) = TxtCreditoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Credito": CpoTxt(NCpo) = TxtCredito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoDocFiscal": CpoTxt(NCpo) = TxtCreditoDocFiscal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoAjuste": CpoTxt(NCpo) = TxtCreditoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoEstorno": CpoTxt(NCpo) = TxtDebitoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoAnterior": CpoTxt(NCpo) = TxtSaldoAnterior: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoDevedor": CpoTxt(NCpo) = TxtSaldoDevedor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DEducoEs": CpoTxt(NCpo) = TxtDeducoes: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsRecolher": CpoTxt(NCpo) = TxtIcmsRecolher: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsObrig": CpoTxt(NCpo) = TxtIcmsObrig: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsVenc": CpoTxt(NCpo) = TxtIcmsVenc: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IcmsReceita": CpoTxt(NCpo) = TxtIcmsReceita: CpoMas(NCpo) = "9999##-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoCredor": CpoTxt(NCpo) = TxtSaldoCredor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValoresExtra": CpoTxt(NCpo) = TxtValoresextra: CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivResumoApuracao WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivResumoApuracao(" + Chr(13)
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
        SQL = "UPDATE LivResumoApuracao SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE EmpMesAno = " + MSqlStr(EmpMesAno)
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
    If TxtEmpMesAno = "" Then Exit Sub
    FocoPoint = False
    TxtEmpMesAno = ""
    TxtDebito = ""
    TxtDebitoDocFiscal = ""
    TxtDebitoAjuste = ""
    TxtDebitoEspecial = ""
    TxtDebitoObrig = ""
    TxtDebitoObrig.Visible = False
    TxtDebitoVenc = ""
    TxtDebitoVenc.Visible = False
    TxtDebitoReceita = ""
    TxtDebitoReceita.Visible = False
    TxtCreditoEstorno = ""
    TxtCredito = ""
    TxtCreditoAjuste = ""
    TxtCreditoDocFiscal = ""
    TxtDebitoEstorno = ""
    TxtSaldoAnterior = ""
    TxtSaldoDevedor = ""
    TxtDeducoes = ""
    TxtIcmsRecolher = ""
    TxtIcmsObrig = ""
    TxtIcmsObrig.Visible = False
    TxtIcmsVenc = ""
    TxtIcmsVenc.Visible = False
    TxtIcmsReceita = ""
    TxtIcmsReceita.Visible = False
    TxtSaldoCredor = ""
    TxtValoresextra = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    LblObrig.Visible = False
    LblVencimento.Visible = False
    LblReceita.Visible = False
    FocoPoint = False
    TxtEmpMesAno.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        'If TxtEmpMesAno  = "" Then TxtEmpMesAno.SetFocus : Exit Sub
        'If TxtDebito  = "" Then TxtDebito.SetFocus : Exit Sub
        'If TxtDebitodocfiscal  = "" Then TxtDebitodocfiscal.SetFocus : Exit Sub
        'If TxtDebitoajuste  = "" Then TxtDebitoajuste.SetFocus : Exit Sub
        'If TxtCreditoestorno  = "" Then TxtCreditoestorno.SetFocus : Exit Sub
        'If TxtCredito  = "" Then TxtCredito.SetFocus : Exit Sub
        'If TxtCreditodocfiscal  = "" Then TxtCreditodocfiscal.SetFocus : Exit Sub
        'If TxtDebitoestorno  = "" Then TxtDebitoestorno.SetFocus : Exit Sub
        'If TxtSaldoanterior  = "" Then TxtSaldoanterior.SetFocus : Exit Sub
        'If TxtSaldodevedor  = "" Then TxtSaldodevedor.SetFocus : Exit Sub
        'If TxtDeducoes  = "" Then TxtDeducoes.SetFocus : Exit Sub
        'If TxtIcmsrecolher  = "" Then TxtIcmsrecolher.SetFocus : Exit Sub
        'If TxtSaldocredor  = "" Then TxtSaldocredor.SetFocus : Exit Sub
        'If TxtValoresextra  = "" Then TxtValoresextra.SetFocus : Exit Sub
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
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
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
        OptNome.Visible = True
        Navega.Visible = True
        DoEvents
        OptEmpMesAno.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivResumoApuracao.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de LivResumoApuracao"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivResumoApuracao.Show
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
            SQL = "SELECT EmpMesAno FROM CadLivResumoApuracao WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
            Set TblLivResumoApuracao = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivResumoApuracao.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                TxtEmpMesAno.SetFocus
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
    'OptEmpMesAno_Click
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
    TxtEmpMesAno.SetFocus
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
    TblLivResumoApuracao.MoveFirst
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
    If TblLivResumoApuracao.BOF Then Exit Sub
    TblLivResumoApuracao.MovePrevious
    If TblLivResumoApuracao.BOF Then Exit Sub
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
    If TblLivResumoApuracao.EOF Then Exit Sub
    TblLivResumoApuracao.MoveNext
    If TblLivResumoApuracao.EOF Then Exit Sub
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
    TblLivResumoApuracao.MoveLast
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
    Navega.SelStart = TblLivResumoApuracao.AbsolutePosition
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
    TblLivResumoApuracao.MoveFirst
    TblLivResumoApuracao.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpMesAno_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivResumoApuracao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT EmpMesAno FROM LivResumoApuracao"
    SQL = SQL + " ORDER BY EmpMesAno"
    Set TblLivResumoApuracao = AbreTabela.SqlSELECT(SQL)
    TblLivResumoApuracao.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEmpMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivResumoApuracao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT EmpMesAno FROM LivResumoApuracao"
    SQL = SQL + " ORDER BY Nome"
    Set TblLivResumoApuracao = AbreTabela.SqlSELECT(SQL)
    TblLivResumoApuracao.MoveFirst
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
Private Sub TxtEmpMesAno_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao <> "I" Then
       TxtEmpMesAno.Locked = False
    End If
    MensStatusBar "[F1]-Grid"
    TxtEmpMesAno.SelStart = 0
    TxtEmpMesAno.SelLength = Len(TxtEmpMesAno)
    TxtEmpMesAno.BackColor = &H80000016
End Sub
Private Sub TxtEmpMesAno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpMesAno = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtEmpMesAno
        FrmGridLivResumoApuracao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtEmpMesAno = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpMesAno_LostFocus()
    TxtEmpMesAno.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtEmpMesAno = "" Then Exit Sub
    TxtEmpMesAno = MFormat(TxtEmpMesAno, "##-####")
    DispLblNavegacao
    SQL = "SELECT EmpMesAno FROM LivResumoApuracao WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
    Set TblLivResumoApuracao = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivResumoApuracao.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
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
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebito_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebito_LostFocus()
    TxtDebito.BackColor = &H80000005
    If Len(TxtDebito) <> 0 Then
        TxtDebito = MFormat(TxtDebito, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitodocfiscal_GotFocus()
    TxtDebitoDocFiscal.SelStart = 0
    TxtDebitoDocFiscal.SelLength = Len(TxtDebitoDocFiscal)
    TxtDebitoDocFiscal.BackColor = &H80000016
End Sub
Private Sub TxtDebitodocfiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitodocfiscal_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitodocfiscal_LostFocus()
    TxtDebitoDocFiscal.BackColor = &H80000005
    If Len(TxtDebitoDocFiscal) <> 0 Then
        TxtDebitoDocFiscal = MFormat(TxtDebitoDocFiscal, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoajuste_GotFocus()
    TxtDebitoAjuste.SelStart = 0
    TxtDebitoAjuste.SelLength = Len(TxtDebitoAjuste)
    TxtDebitoAjuste.BackColor = &H80000016
End Sub
Private Sub TxtDebitoajuste_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoajuste_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoajuste_LostFocus()
    TxtDebitoAjuste.BackColor = &H80000005
    If Len(TxtDebitoAjuste) <> 0 Then
        TxtDebitoAjuste = MFormat(TxtDebitoAjuste, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoEspecial_Change()
    If Len(TxtDebitoEspecial) <> 0 Then
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtDebitoObrig.Visible = True
        TxtDebitoVenc.Visible = True
        TxtDebitoReceita.Visible = True
    End If
End Sub
Private Sub TxtDebitoEspecial_GotFocus()
    TxtDebitoEspecial.SelStart = 0
    TxtDebitoEspecial.SelLength = Len(TxtDebitoEspecial)
    TxtDebitoEspecial.BackColor = &H80000016
End Sub
Private Sub TxtDebitoEspecial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoEspecial_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoEspecial_LostFocus()
    TxtDebitoEspecial.BackColor = &H80000005
    If Len(TxtDebitoEspecial) <> 0 Then
        TxtDebitoEspecial = MFormat(TxtDebitoEspecial, "999999999999#,##")
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtDebitoObrig.Visible = True
        TxtDebitoVenc.Visible = True
        TxtDebitoReceita.Visible = True
    End If
End Sub
Private Sub TxtDebitoObrig_GotFocus()
    TxtDebitoObrig.SelStart = 0
    TxtDebitoObrig.SelLength = Len(TxtDebitoObrig)
    TxtDebitoObrig.BackColor = &H80000016
End Sub
Private Sub TxtDebitoObrig_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoObrig_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoObrig_LostFocus()
    TxtDebitoObrig.BackColor = &H80000005
    If Len(TxtDebitoEspecial) <> 0 Then
        If Len(TxtDebitoObrig) = 0 Then TxtDebitoObrig.SetFocus
    End If
End Sub
Private Sub TxtDebitoVenc_GotFocus()
    If Opcao = "I" And (TxtDebitoVenc = "" Or MVal(TxtDebitoVenc) = 0) Then
        TxtDebitoVenc = CStr(TblWorkEmp("Data"))
    End If
    TxtDebitoVenc.SelStart = 0
    TxtDebitoVenc.SelLength = Len(TxtDebitoVenc)
    TxtDebitoVenc.BackColor = &H80000016
End Sub
Private Sub TxtDebitoVenc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoVenc_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoVenc_LostFocus()
    TxtDebitoVenc.BackColor = &H80000005
    If Len(TxtDebitoEspecial) <> 0 Then
        If Len(TxtDebitoVenc) <> 0 Then
            Set Foco = Me.TxtDebitoVenc
            MascTip = "##/##/####": MascCpo = TxtDebitoVenc: Mascara: TxtDebitoVenc = MascRet
        Else
            TxtDebitoVenc.SetFocus
        End If
    End If
End Sub
Private Sub TxtDebitoReceita_GotFocus()
    TxtDebitoReceita.SelStart = 0
    TxtDebitoReceita.SelLength = Len(TxtDebitoReceita)
    TxtDebitoReceita.BackColor = &H80000016
End Sub
Private Sub TxtDebitoReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoReceita_KeyPress(KeyAscii As Integer)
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
End Sub
Private Sub TxtDebitoReceita_LostFocus()
    TxtDebitoReceita.BackColor = &H80000005
    If Len(TxtDebitoReceita) <> 0 Then
        If Len(TxtDebitoReceita) = 0 Then TxtDebitoReceita.SetFocus
    End If
End Sub
Private Sub TxtCreditoestorno_GotFocus()
    TxtCreditoEstorno.SelStart = 0
    TxtCreditoEstorno.SelLength = Len(TxtCreditoEstorno)
    TxtCreditoEstorno.BackColor = &H80000016
End Sub
Private Sub TxtCreditoestorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoestorno_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditoestorno_LostFocus()
    TxtCreditoEstorno.BackColor = &H80000005
    If Len(TxtCreditoEstorno) <> 0 Then
        TxtCreditoEstorno = MFormat(TxtCreditoEstorno, "999999999999#,##")
    End If
End Sub
Private Sub TxtCredito_GotFocus()
    TxtCredito.SelStart = 0
    TxtCredito.SelLength = Len(TxtCredito)
    TxtCredito.BackColor = &H80000016
End Sub
Private Sub TxtCredito_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCredito_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCredito_LostFocus()
    TxtCredito.BackColor = &H80000005
    If Len(TxtCredito) <> 0 Then
        TxtCredito = MFormat(TxtCredito, "999999999999#,##")
    End If
End Sub
Private Sub TxtCreditodocfiscal_GotFocus()
    TxtCreditoDocFiscal.SelStart = 0
    TxtCreditoDocFiscal.SelLength = Len(TxtCreditoDocFiscal)
    TxtCreditoDocFiscal.BackColor = &H80000016
End Sub
Private Sub TxtCreditodocfiscal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditodocfiscal_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditodocfiscal_LostFocus()
    TxtCreditoDocFiscal.BackColor = &H80000005
    If Len(TxtCreditoDocFiscal) <> 0 Then
        TxtCreditoDocFiscal = MFormat(TxtCreditoDocFiscal, "999999999999#,##")
    End If
End Sub
Private Sub TxtCreditoAjuste_GotFocus()
    TxtCreditoAjuste.SelStart = 0
    TxtCreditoAjuste.SelLength = Len(TxtCreditoAjuste)
    TxtCreditoAjuste.BackColor = &H80000016
End Sub
Private Sub TxtCreditoAjuste_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCreditoAjuste_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCreditoAjuste_LostFocus()
    TxtCreditoAjuste.BackColor = &H80000005
    If Len(TxtCreditoAjuste) <> 0 Then
        TxtCreditoAjuste = MFormat(TxtCreditoAjuste, "999999999999#,##")
    End If
End Sub
Private Sub TxtDebitoestorno_GotFocus()
    TxtDebitoEstorno.SelStart = 0
    TxtDebitoEstorno.SelLength = Len(TxtDebitoEstorno)
    TxtDebitoEstorno.BackColor = &H80000016
End Sub
Private Sub TxtDebitoestorno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebitoestorno_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDebitoestorno_LostFocus()
    TxtDebitoEstorno.BackColor = &H80000005
    If Len(TxtDebitoEstorno) <> 0 Then
        TxtDebitoEstorno = MFormat(TxtDebitoEstorno, "999999999999#,##")
    End If
End Sub
Private Sub TxtSaldoanterior_GotFocus()
    TxtSaldoAnterior.SelStart = 0
    TxtSaldoAnterior.SelLength = Len(TxtSaldoAnterior)
    TxtSaldoAnterior.BackColor = &H80000016
End Sub
Private Sub TxtSaldoanterior_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoanterior_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSaldoanterior_LostFocus()
    TxtSaldoAnterior.BackColor = &H80000005
    If Len(TxtSaldoAnterior) <> 0 Then
        TxtSaldoAnterior = MFormat(TxtSaldoAnterior, "999999999999#,##")
    End If
End Sub
Private Sub TxtSaldoDevedor_GotFocus()
    TxtSaldoDevedor.SelStart = 0
    TxtSaldoDevedor.SelLength = Len(TxtSaldoDevedor)
    TxtSaldoDevedor.BackColor = &H80000016
End Sub
Private Sub TxtSaldoDevedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoDevedor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSaldoDevedor_LostFocus()
    TxtSaldoDevedor.BackColor = &H80000005
    If Len(TxtSaldoDevedor) <> 0 Then
        TxtSaldoDevedor = MFormat(TxtSaldoDevedor, "999999999999#,##")
    End If
End Sub
Private Sub TxtDeducoes_GotFocus()
    TxtDeducoes.SelStart = 0
    TxtDeducoes.SelLength = Len(TxtDeducoes)
    TxtDeducoes.BackColor = &H80000016
End Sub
Private Sub TxtDeducoes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDeducoes_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDeducoes_LostFocus()
    TxtDeducoes.BackColor = &H80000005
    If Len(TxtDeducoes) <> 0 Then
        TxtDeducoes = MFormat(TxtDeducoes, "999999999999#,##")
    End If
End Sub
Private Sub TxtIcmsRecolher_Change()
    If Len(TxtIcmsRecolher) <> 0 Then
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtIcmsObrig.Visible = True
        TxtIcmsVenc.Visible = True
        TxtIcmsReceita.Visible = True
    End If
End Sub
Private Sub TxtIcmsrecolher_GotFocus()
    TxtIcmsRecolher.SelStart = 0
    TxtIcmsRecolher.SelLength = Len(TxtIcmsRecolher)
    TxtIcmsRecolher.BackColor = &H80000016
End Sub
Private Sub TxtIcmsrecolher_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsrecolher_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsrecolher_LostFocus()
    TxtIcmsRecolher.BackColor = &H80000005
    If Len(TxtIcmsRecolher) <> 0 Then
        TxtIcmsRecolher = MFormat(TxtIcmsRecolher, "999999999999#,##")
        LblObrig.Visible = True
        LblVencimento.Visible = True
        LblReceita.Visible = True
        TxtIcmsObrig.Visible = True
        TxtIcmsVenc.Visible = True
        TxtIcmsReceita.Visible = True
    End If
End Sub
Private Sub TxtIcmsObrig_GotFocus()
    TxtIcmsObrig.SelStart = 0
    TxtIcmsObrig.SelLength = Len(TxtIcmsObrig)
    TxtIcmsObrig.BackColor = &H80000016
End Sub
Private Sub TxtIcmsObrig_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsObrig_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsObrig_LostFocus()
    TxtIcmsObrig.BackColor = &H80000005
    If Len(TxtIcmsRecolher) <> 0 Then
        If Len(TxtIcmsObrig) = 0 Then TxtIcmsObrig.SetFocus
    End If
End Sub
Private Sub TxtIcmsVenc_GotFocus()
    If Opcao = "I" And (TxtIcmsVenc = "" Or MVal(TxtIcmsVenc) = 0) Then
        TxtIcmsVenc = CStr(TblWorkEmp("Data"))
    End If
    TxtIcmsVenc.SelStart = 0
    TxtIcmsVenc.SelLength = Len(TxtIcmsVenc)
    TxtIcmsVenc.BackColor = &H80000016
End Sub
Private Sub TxtIcmsVenc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsVenc_KeyPress(KeyAscii As Integer)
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
Private Sub TxtIcmsVenc_LostFocus()
    TxtIcmsVenc.BackColor = &H80000005
    If Len(TxtIcmsRecolher) <> 0 Then
        If Len(TxtIcmsVenc) <> 0 Then
            Set Foco = Me.TxtIcmsVenc
            MascTip = "##/##/####": MascCpo = TxtIcmsVenc: Mascara: TxtIcmsVenc = MascRet
        Else
            TxtDebitoVenc.SetFocus
        End If
    End If
End Sub
Private Sub TxtIcmsReceita_GotFocus()
    TxtIcmsReceita.SelStart = 0
    TxtIcmsReceita.SelLength = Len(TxtIcmsReceita)
    TxtIcmsReceita.BackColor = &H80000016
End Sub
Private Sub TxtIcmsReceita_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIcmsReceita_KeyPress(KeyAscii As Integer)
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
End Sub
Private Sub TxtIcmsReceita_LostFocus()
    TxtIcmsReceita.BackColor = &H80000005
    If Len(TxtIcmsReceita) <> 0 Then
        If Len(TxtIcmsReceita) = 0 Then TxtIcmsReceita.SetFocus
    End If
End Sub
Private Sub TxtSaldoCredor_GotFocus()
    TxtSaldoCredor.SelStart = 0
    TxtSaldoCredor.SelLength = Len(TxtSaldoCredor)
    TxtSaldoCredor.BackColor = &H80000016
End Sub
Private Sub TxtSaldoCredor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaldoCredor_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSaldoCredor_LostFocus()
    TxtSaldoCredor.BackColor = &H80000005
    If Len(TxtSaldoCredor) <> 0 Then
        TxtSaldoCredor = MFormat(TxtSaldoCredor, "999999999999#,##")
    End If
End Sub
Private Sub TxtValoresextra_GotFocus()
    TxtValoresextra.SelStart = 0
    TxtValoresextra.SelLength = Len(TxtValoresextra)
    TxtValoresextra.BackColor = &H80000016
End Sub
Private Sub TxtValoresextra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValoresextra_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValoresextra_LostFocus()
    TxtValoresextra.BackColor = &H80000005
    If Len(TxtValoresextra) <> 0 Then
        TxtValoresextra = MFormat(TxtValoresextra, "999999999999#,##")
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
