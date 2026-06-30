VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form FrmLivRelApuracaoIpi 
   Caption         =   "Cadastro de Apuracao de Ipi"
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
   Icon            =   "FrmLivRelApuracaoIpi.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   0
      TabIndex        =   0
      Top             =   390
      Width           =   11355
      Begin VB.TextBox TxtEmpMesAno 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   7
         TabIndex        =   2
         Top             =   150
         Width           =   840
      End
      Begin VB.TextBox TxtSaldoAnterior 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   4
         Top             =   510
         Width           =   1920
      End
      Begin VB.TextBox TxtDebito 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   6
         Top             =   870
         Width           =   1920
      End
      Begin VB.TextBox TxtDebitoEstorno 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   8
         Top             =   1230
         Width           =   1920
      End
      Begin VB.TextBox TxtDebitoAjuste 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   10
         Top             =   1590
         Width           =   1920
      End
      Begin VB.TextBox TxtCredito 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   12
         Top             =   1950
         Width           =   1920
      End
      Begin VB.TextBox TxtCreditoEstorno 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   14
         Top             =   2310
         Width           =   1920
      End
      Begin VB.TextBox TxtCreditoAjuste 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   16
         Top             =   2670
         Width           =   1920
      End
      Begin VB.TextBox TxtSaldoDevedor 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   18
         Top             =   3030
         Width           =   1920
      End
      Begin VB.TextBox TxtDeducoes 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   20
         Top             =   3390
         Width           =   1920
      End
      Begin VB.TextBox TxtIpiRecolher 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   22
         Top             =   3750
         Width           =   1920
      End
      Begin VB.TextBox TxtSaldoCredor 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3500
         MaxLength       =   16
         TabIndex        =   24
         Top             =   4080
         Width           =   1920
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   25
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
         TabIndex        =   26
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivRelApuracaoIpi.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   27
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivRelApuracaoIpi.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   28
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
         TabIndex        =   29
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivRelApuracaoIpi.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivRelApuracaoIpi.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   31
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivRelApuracaoIpi.frx":2612
      End
      Begin VB.OptionButton OptEmpMesAno 
         Caption         =   "EmpMesAno"
         Height          =   315
         Left            =   5535
         TabIndex        =   32
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptMesAno 
         Caption         =   "MesAno"
         Height          =   315
         Left            =   7360
         TabIndex        =   33
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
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
         Top             =   5340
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
               Picture         =   "FrmLivRelApuracaoIpi.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivRelApuracaoIpi.frx":4CBC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   35
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivRelApuracaoIpi.frx":4FD6
      End
      Begin Threed.SSCommand CmdCalcular 
         Height          =   1020
         Left            =   345
         TabIndex        =   37
         ToolTipText     =   "Efetivar"
         Top             =   3090
         Width           =   1230
         _Version        =   65536
         _ExtentX        =   2170
         _ExtentY        =   1799
         _StockProps     =   78
         Caption         =   "&Calcular"
         AutoSize        =   1
         Picture         =   "FrmLivRelApuracaoIpi.frx":58B0
      End
      Begin Threed.SSCommand CmdImportar 
         Height          =   1020
         Left            =   345
         TabIndex        =   38
         ToolTipText     =   "Efetivar"
         Top             =   720
         Width           =   1230
         _Version        =   65536
         _ExtentX        =   2170
         _ExtentY        =   1799
         _StockProps     =   78
         Caption         =   "&Importar"
         AutoSize        =   1
         Picture         =   "FrmLivRelApuracaoIpi.frx":5BCA
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2000
         Left            =   8040
         Picture         =   "FrmLivRelApuracaoIpi.frx":5EE4
         Stretch         =   -1  'True
         Top             =   1470
         Width           =   2000
      End
      Begin VB.Label LblEmpMesAno 
         AutoSize        =   -1  'True
         Caption         =   "&Emp/MesAno :"
         Height          =   210
         Left            =   180
         TabIndex        =   1
         Top             =   150
         Width           =   1035
      End
      Begin VB.Label LblSaldoAnterior 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Anterior :"
         Height          =   210
         Left            =   2205
         TabIndex        =   3
         Top             =   510
         Width           =   1125
      End
      Begin VB.Label LblDebito 
         AutoSize        =   -1  'True
         Caption         =   "&Debito :"
         Height          =   210
         Left            =   2200
         TabIndex        =   5
         Top             =   870
         Width           =   540
      End
      Begin VB.Label LblDebitoEstorno 
         AutoSize        =   -1  'True
         Caption         =   "&Debito Estorno :"
         Height          =   210
         Left            =   2205
         TabIndex        =   7
         Top             =   1230
         Width           =   1140
      End
      Begin VB.Label LblDebitoAjuste 
         AutoSize        =   -1  'True
         Caption         =   "&Debito Ajuste :"
         Height          =   210
         Left            =   2205
         TabIndex        =   9
         Top             =   1590
         Width           =   1050
      End
      Begin VB.Label LblCredito 
         AutoSize        =   -1  'True
         Caption         =   "&Credito :"
         Height          =   210
         Left            =   2200
         TabIndex        =   11
         Top             =   1950
         Width           =   600
      End
      Begin VB.Label LblCreditoEstorno 
         AutoSize        =   -1  'True
         Caption         =   "&Credito Estorno :"
         Height          =   210
         Left            =   2205
         TabIndex        =   13
         Top             =   2310
         Width           =   1200
      End
      Begin VB.Label LblCreditoAjuste 
         AutoSize        =   -1  'True
         Caption         =   "&Credito Ajuste :"
         Height          =   210
         Left            =   2205
         TabIndex        =   15
         Top             =   2670
         Width           =   1110
      End
      Begin VB.Label LblSaldoDevedor 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Devedor :"
         Height          =   210
         Left            =   2205
         TabIndex        =   17
         Top             =   3030
         Width           =   1155
      End
      Begin VB.Label LblDeducoes 
         AutoSize        =   -1  'True
         Caption         =   "&Deducoes : "
         Height          =   210
         Left            =   2200
         TabIndex        =   19
         Top             =   3390
         Width           =   870
      End
      Begin VB.Label LblIpiRecolher 
         AutoSize        =   -1  'True
         Caption         =   "&Ipi Recolher :"
         Height          =   210
         Left            =   2205
         TabIndex        =   21
         Top             =   3750
         Width           =   930
      End
      Begin VB.Label LblSaldoCredor 
         AutoSize        =   -1  'True
         Caption         =   "&Saldo Credor :"
         Height          =   210
         Left            =   2205
         TabIndex        =   23
         Top             =   4080
         Width           =   1035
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
         TabIndex        =   36
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   34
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
Attribute VB_Name = "FrmLivRelApuracaoIpi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer

Dim Opcao As String
Dim TblLivResumoApuracaoIpi As Recordset
Dim TblLivResumoApuracaoIpiAux As Recordset
Dim EmpMesAno As String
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
    '********************************************************************************
    '                    HELP
    '********************************************************************************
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
    OptMesAno.Visible = False
    OptEmpMesAno.Value = False
    OptMesAno.Value = False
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
    TxtSaldoAnterior.Enabled = True
    TxtDebito.Enabled = True
    TxtDebitoEstorno.Enabled = True
    TxtDebitoAjuste.Enabled = True
    TxtCredito.Enabled = True
    TxtCreditoEstorno.Enabled = True
    TxtCreditoAjuste.Enabled = True
    TxtSaldoDevedor.Enabled = True
    TxtDeducoes.Enabled = True
    TxtIpiRecolher.Enabled = True
    TxtSaldoCredor.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpMesAno.Enabled = False
    TxtSaldoAnterior.Enabled = False
    TxtDebito.Enabled = False
    TxtDebitoEstorno.Enabled = False
    TxtDebitoAjuste.Enabled = False
    TxtCredito.Enabled = False
    TxtCreditoEstorno.Enabled = False
    TxtCreditoAjuste.Enabled = False
    TxtSaldoDevedor.Enabled = False
    TxtDeducoes.Enabled = False
    TxtIpiRecolher.Enabled = False
    TxtSaldoCredor.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivResumoApuracaoIpi.EOF Or TblLivResumoApuracaoIpi.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivResumoApuracaoIpi WHERE EmpMesAno = " + MSqlStr(TblLivResumoApuracaoIpi("EmpMesAno"))
    Set TblLivResumoApuracaoIpiAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivResumoApuracaoIpiAux("EmpMesAno"))) Then TxtEmpMesAno = Trim(TblLivResumoApuracaoIpiAux("EmpMesAno")) Else TxtEmpMesAno = ""
    If Not (IsNull(TblLivResumoApuracaoIpiAux("SaldoAnterior"))) Then TxtSaldoAnterior = MFormat(TblLivResumoApuracaoIpiAux("SaldoAnterior"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("Debito"))) Then TxtDebito = MFormat(TblLivResumoApuracaoIpiAux("Debito"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("DebitoEstorno"))) Then TxtDebitoEstorno = MFormat(TblLivResumoApuracaoIpiAux("DebitoEstorno"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("DebitoAjuste"))) Then TxtDebitoAjuste = MFormat(TblLivResumoApuracaoIpiAux("DebitoAjuste"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("Credito"))) Then TxtCredito = MFormat(TblLivResumoApuracaoIpiAux("Credito"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("CreditoEstorno"))) Then TxtCreditoEstorno = MFormat(TblLivResumoApuracaoIpiAux("CreditoEstorno"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("CreditoAjuste"))) Then TxtCreditoAjuste = MFormat(TblLivResumoApuracaoIpiAux("CreditoAjuste"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("SaldoDevedor"))) Then TxtSaldoDevedor = MFormat(TblLivResumoApuracaoIpiAux("SaldoDevedor"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("deDucoes"))) Then TxtDeducoes = MFormat(TblLivResumoApuracaoIpiAux("deDucoes"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("IpiRecolher"))) Then TxtIpiRecolher = MFormat(TblLivResumoApuracaoIpiAux("IpiRecolher"), "999999999999#,##")
    If Not (IsNull(TblLivResumoApuracaoIpiAux("SaldoCredor"))) Then TxtSaldoCredor = MFormat(TblLivResumoApuracaoIpiAux("SaldoCredor"), "999999999999#,##")
    EmpMesAno = TxtEmpMesAno
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtEmpMesAno <> "" Then
        LblNavegacao = TxtEmpMesAno + " " + TxtMesAno
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtEmpMesAno = "" Then Exit Sub
    CmdCalcular_Click
    Botao_Gravar
End Sub
Private Sub CmdImportar_Click()
    If TxtEmpMesAno = "" Then Exit Sub
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT SUM (Ipi) AS  ValorIpi" + Chr(13)
    SQL = SQL + " FROM   EstGemsItem" + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro" + Chr(13)
    SQL = SQL + "                    FROM   EstGems" + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    AND   TipoGems = '1'" + Chr(13)
    SQL = SQL + "                    AND   SubStr(Cfop,1,1)= '3'" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    Set TblCred = AbreTabela.SqlSELECT(SQL)
    TxtCredito = PFormat(TblCred(0), "999999999999#.##")
    Set TblCred = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM (ValorIpi) AS  ValorIpi" + Chr(13)
    SQL = SQL + " FROM   VendaPedidoItem" + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro" + Chr(13)
    SQL = SQL + "                    FROM   VendaPedido" + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   DataPedido " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + "                    AND   SUBSTR(Cfop,2) = '152'" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    Set TblDeb = AbreTabela.SqlSELECT(SQL)
    TxtDebito = PFormat(TblDeb(0), "999999999999#.##")
    Set TblDeb = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    CmdCalcular_Click
End Sub
Private Sub CmdCalcular_Click()
    If TxtEmpMesAno = "" Then Exit Sub
    TxtSaldoAnterior = PFormat(TxtSaldoAnterior, "999999999999#.##")
    TxtDebito = PFormat(TxtDebito, "999999999999#.##")
    TxtDebitoEstorno = PFormat(TxtDebitoEstorno, "999999999999#.##")
    TxtDebitoAjuste = PFormat(TxtDebitoAjuste, "999999999999#.##")
    TxtCredito = PFormat(TxtCredito, "999999999999#.##")
    TxtCreditoEstorno = PFormat(TxtCreditoEstorno, "999999999999#.##")
    TxtCreditoAjuste = PFormat(TxtCreditoAjuste, "999999999999#.##")
    SaldoDevedor = MVal(TxtSaldoAnterior)
    SaldoDevedor = SaldoDevedor + MVal(TxtDebito) + MVal(TxtDebitoEstorno) + MVal(TxtDebitoAjuste)
    SaldoDevedor = SaldoDevedor - MVal(TxtCredito) - MVal(TxtCreditoEstorno) - MVal(TxtCreditoAjuste)
    If SaldoDevedor > 0 Then
        TxtSaldoDevedor = PFormat(SaldoDevedor, "999999999999#.##")
    Else
        TxtSaldoDevedor = PFormat(0, "999999999999#.##")
    End If
    TxtDeducoes = PFormat(TxtDeducoes, "999999999999#.##")
    IpiRecolher = SaldoDevedor - MVal(TxtDeducoes)
    If IpiRecolher > 0 Then
        TxtIpiRecolher = PFormat(IpiRecolher, "999999999999#.##")
        TxtSaldoCredor = PFormat(0, "999999999999#.##")
    Else
        TxtIpiRecolher = PFormat(0, "999999999999#.##")
        TxtSaldoCredor = PFormat(Abs(IpiRecolher), "999999999999#.##")
    End If
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtEmpMesAno.BackColor = &H80000005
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
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpMesAno": CpoTxt(NCpo) = TxtEmpMesAno: CpoMas(NCpo) = "A7"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoAnterior": CpoTxt(NCpo) = TxtSaldoAnterior: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Debito": CpoTxt(NCpo) = TxtDebito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoEstorno": CpoTxt(NCpo) = TxtDebitoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebitoAjuste": CpoTxt(NCpo) = TxtDebitoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Credito": CpoTxt(NCpo) = TxtCredito: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoEstorno": CpoTxt(NCpo) = TxtCreditoEstorno: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CreditoAjuste": CpoTxt(NCpo) = TxtCreditoAjuste: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoDevedor": CpoTxt(NCpo) = TxtSaldoDevedor: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "deDucoes": CpoTxt(NCpo) = TxtDeducoes: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "IpiRecolher": CpoTxt(NCpo) = TxtIpiRecolher: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SaldoCredor": CpoTxt(NCpo) = TxtSaldoCredor: CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM LivResumoApuracaoIpi WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivResumoApuracaoIpi(" + Chr(13)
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
        SQL = "UPDATE LivResumoApuracaoIpi SET " + Chr(13)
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
    On Error GoTo 0
    If Left(Err.Description, 9) = "ORA-02292" Then
        MsErr = UCase(CStr(Mid(Err.Description, 11)))
        Ms = Mid(MsErr, InStr(MsErr, "("))
        MsgBox Ms, vbCritical, "Atenção!"
        Screen.MousePointer = 0
    Else
        Ms = Err.Description
        MsgBox Ms, vbCritical, "Atenção!"
    End If
    '****************************************************************************************************************************
    Arquivo.RollbackTrans
    '****************************************************************************************************************************
    Exit Sub
ExitSub:
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    If TxtEmpMesAno = "" Then Exit Sub
    FocoPoint = False
    TxtEmpMesAno = ""
    TxtSaldoAnterior = ""
    TxtDebito = ""
    TxtDebitoEstorno = ""
    TxtDebitoAjuste = ""
    TxtCredito = ""
    TxtCreditoEstorno = ""
    TxtCreditoAjuste = ""
    TxtSaldoDevedor = ""
    TxtDeducoes = ""
    TxtIpiRecolher = ""
    TxtSaldoCredor = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtEmpMesAno.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '****************************************************************************************************************************
        'If TxtEmpMesAno  = "" Then TxtEmpMesAno.SetFocus : Exit Sub
        'If TxtSaldoAnterior  = "" Then TxtSaldoAnterior.SetFocus : Exit Sub
        'If TxtDebito  = "" Then TxtDebito.SetFocus : Exit Sub
        'If TxtDebitoEstorno  = "" Then TxtDebitoEstorno.SetFocus : Exit Sub
        'If TxtDebitoAjuste  = "" Then TxtDebitoAjuste.SetFocus : Exit Sub
        'If TxtCredito  = "" Then TxtCredito.SetFocus : Exit Sub
        'If TxtCreditoEstorno  = "" Then TxtCreditoEstorno.SetFocus : Exit Sub
        'If TxtCreditoAjuste  = "" Then TxtCreditoAjuste.SetFocus : Exit Sub
        'If TxtSaldoDevedor  = "" Then TxtSaldoDevedor.SetFocus : Exit Sub
        'If TxtDeducoes  = "" Then TxtDeducoes.SetFocus : Exit Sub
        'If TxtIpiRecolher  = "" Then TxtIpiRecolher.SetFocus : Exit Sub
        'If TxtSaldoCredor  = "" Then TxtSaldoCredor.SetFocus : Exit Sub
        '****************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    '****************************************************************************************************************************
    CmdOkEfetivar.Visible = False
    '****************************************************************************************************************************
    CmdImportar.Visible = False
    CmdCalcular.Visible = False
    '****************************************************************************************************************************
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        '****************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '****************************************************************************************************************************
        CmdImportar.Visible = True
        CmdCalcular.Visible = True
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
        CmdImportar.Visible = True
        CmdCalcular.Visible = True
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
        OptMesAno.Visible = True
        Navega.Visible = True
        DoEvents
        OptEmpMesAno.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivResumoApuracaoIpi.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivResumoApuracaoIpi"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivResumoApuracaoIpi.Show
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
        If EmpMesAno <> TxtEmpMesAno Then
            SQL = "SELECT EmpMesAno FROM LivResumoApuracaoIpi WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
            Set TblLivResumoApuracaoIpi = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivResumoApuracaoIpi.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
    If KeyAscii = 27 Then
        If Opcao <> "I" Then
            Limpa_Campos
        End If
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblLivResumoApuracaoIpi.MoveFirst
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
    If TblLivResumoApuracaoIpi.BOF Then Exit Sub
    TblLivResumoApuracaoIpi.MovePrevious
    If TblLivResumoApuracaoIpi.BOF Then Exit Sub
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
    If TblLivResumoApuracaoIpi.EOF Then Exit Sub
    TblLivResumoApuracaoIpi.MoveNext
    If TblLivResumoApuracaoIpi.EOF Then Exit Sub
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
    TblLivResumoApuracaoIpi.MoveLast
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
    Navega.SelStart = TblLivResumoApuracaoIpi.AbsolutePosition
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
    TblLivResumoApuracaoIpi.MoveFirst
    TblLivResumoApuracaoIpi.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpMesAno_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivResumoApuracaoIpi"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT EmpMesAno FROM LivResumoApuracaoIpi"
    SQL = SQL + " ORDER BY EmpMesAno"
    Set TblLivResumoApuracaoIpi = AbreTabela.SqlSELECT(SQL)
    TblLivResumoApuracaoIpi.MoveFirst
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
Private Sub OptMesAno_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivResumoApuracaoIpi"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT EmpMesAno FROM LivResumoApuracaoIpi"
    SQL = SQL + " ORDER BY MesAno"
    Set TblLivResumoApuracaoIpi = AbreTabela.SqlSELECT(SQL)
    TblLivResumoApuracaoIpi.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtEmpMesAno_DblClick()
    If Opcao = "E" Or Opcao = "A" Or Opcao = "V" Then
        SQL = " SELECT MAX(EmpMesAno)" + Chr(13)
        SQL = SQL + "  FROM LivResumoApuracaoIpi"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TxtEmpMesAno = MNull(TblCons(0))
        End If
        Set TblCons = Nothing
        TxtEmpMesAno.SelStart = 0
        TxtEmpMesAno.SelLength = Len(TxtEmpMesAno)
        TxtEmpMesAno.BackColor = &H80000016
    End If
End Sub
Private Sub TxtEmpMesAno_GotFocus()
    If Opcao = "" Then Exit Sub
    TxtEmpMesAno.Locked = True
    TxtEmpMesAno = TblWorkEmp("Empresa") + "/" + Format(TblWorkEmp("Data"), "MMYY")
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
        FrmGridLivResumoApuracaoIpi.Show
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
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
   'TxtEmpMesAno = MFormat(TxtEmpMesAno, "##/####")
    TxtEmpMesAno = TblWorkEmp("Empresa") + "/" + Format(TblWorkEmp("Data"), "MMYY")
    DispLblNavegacao
    SQL = "SELECT EmpMesAno FROM LivResumoApuracaoIpi WHERE EmpMesAno = " + MSqlStr(TxtEmpMesAno)
    Set TblLivResumoApuracaoIpi = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivResumoApuracaoIpi.EOF) Then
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
        If Opcao = "A" Then Ler_Tabela: Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
Private Sub TxtIpiRecolher_GotFocus()
    TxtIpiRecolher.SelStart = 0
    TxtIpiRecolher.SelLength = Len(TxtIpiRecolher)
    TxtIpiRecolher.BackColor = &H80000016
End Sub
Private Sub TxtIpiRecolher_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIpiRecolher_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIpiRecolher_LostFocus()
    TxtIpiRecolher.BackColor = &H80000005
    If Len(TxtIpiRecolher) <> 0 Then
        TxtIpiRecolher = MFormat(TxtIpiRecolher, "999999999999#,##")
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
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
Private Sub Form_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
End Sub
