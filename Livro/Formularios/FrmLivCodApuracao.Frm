VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivCodApuracao 
   Caption         =   "Cadastro de Códigos de Apurações Físcais/Sped"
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
   Icon            =   "FrmLivCodApuracao.frx":0000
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
      Top             =   390
      Width           =   11355
      Begin VB.TextBox TxtFemFcp 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10170
         MaxLength       =   1
         TabIndex        =   7
         ToolTipText     =   "Fundo de Erradicação a Miséria/Fundo de Combate a Pobreza"
         Top             =   510
         Width           =   307
      End
      Begin VB.TextBox TxtGiaFormaLegal 
         Height          =   315
         Left            =   6540
         MaxLength       =   300
         TabIndex        =   20
         Top             =   3780
         Width           =   4700
      End
      Begin VB.TextBox TxtGiaOcorrencia 
         Height          =   315
         Left            =   1830
         MaxLength       =   300
         TabIndex        =   18
         Top             =   3780
         Width           =   4700
      End
      Begin VB.TextBox TxtGiaSubItem 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   810
         MaxLength       =   6
         TabIndex        =   16
         Top             =   3780
         Width           =   1020
      End
      Begin VB.TextBox TxtGiaTp 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   480
         MaxLength       =   1
         TabIndex        =   14
         ToolTipText     =   "(2) Outros Débitos (3) Estorno de Creditos (7) Outros Creditos (8)Estorno de Débitos (9) Dedução"
         Top             =   3780
         Width           =   330
      End
      Begin VB.TextBox TxtStatus 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5160
         MaxLength       =   1
         TabIndex        =   4
         Top             =   525
         Width           =   307
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1500
         MaxLength       =   10
         TabIndex        =   2
         Top             =   500
         Width           =   1200
      End
      Begin VB.TextBox TxtNome 
         Height          =   700
         Left            =   1500
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Top             =   870
         Width           =   9000
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   1545
         Left            =   1500
         MaxLength       =   1024
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   11
         Top             =   1590
         Width           =   9000
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   21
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
         TabIndex        =   22
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCodApuracao.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   23
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCodApuracao.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   24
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
         TabIndex        =   25
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCodApuracao.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   26
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivCodApuracao.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   27
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivCodApuracao.frx":2052
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   315
         Left            =   7400
         TabIndex        =   29
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Código"
         Height          =   315
         Left            =   5535
         TabIndex        =   28
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10800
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
         Left            =   180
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
               Picture         =   "FrmLivCodApuracao.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivCodApuracao.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   31
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivCodApuracao.frx":4A16
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Fem/Fcp :"
         Height          =   210
         Left            =   9240
         TabIndex        =   6
         Top             =   540
         Width           =   705
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Forma Legal"
         Height          =   210
         Left            =   6600
         TabIndex        =   19
         Top             =   3500
         Width           =   885
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Ocorrência"
         Height          =   210
         Left            =   1890
         TabIndex        =   17
         Top             =   3500
         Width           =   810
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cod.SubItem"
         Height          =   210
         Left            =   930
         TabIndex        =   15
         Top             =   3500
         Width           =   900
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "TP_AJ"
         Height          =   210
         Left            =   360
         TabIndex        =   13
         Top             =   3500
         Width           =   465
      End
      Begin VB.Label LblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "GIA :"
         Height          =   210
         Left            =   60
         TabIndex        =   12
         Top             =   3780
         Width           =   360
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Status :"
         Height          =   210
         Left            =   4470
         TabIndex        =   3
         Top             =   525
         Width           =   555
      End
      Begin VB.Label LblTipo 
         Caption         =   "(A)puração   (I)nformação"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5460
         TabIndex        =   5
         Top             =   525
         Width           =   1200
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   250
         TabIndex        =   1
         Top             =   500
         Width           =   585
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   250
         TabIndex        =   8
         Top             =   870
         Width           =   495
      End
      Begin VB.Label LblObservacao 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   210
         Left            =   255
         TabIndex        =   10
         Top             =   1590
         Width           =   990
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
         TabIndex        =   32
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   30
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
Attribute VB_Name = "FrmLivCodApuracao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivCodApuracao As Recordset
Dim TblLivCodApuracaoAux As Recordset
Dim Codigo As String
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
    OptNome.Visible = False
    OptCodigo.Visible = False
    OptNome.Value = False
    OptCodigo.Value = False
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
    TxtCodigo.Enabled = True
    TxtNome.Enabled = True
    TxtStatus.Enabled = True
    TxtFemFcp.Enabled = True
    TxtObservacao.Enabled = True
    TxtGiaTp.Enabled = True
    TxtGiaSubItem.Enabled = True
    TxtGiaOcorrencia.Enabled = True
    TxtGiaFormaLegal.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtStatus.Enabled = False
    TxtFemFcp.Enabled = False
    TxtObservacao.Enabled = False
    TxtGiaTp.Enabled = False
    TxtGiaSubItem.Enabled = False
    TxtGiaOcorrencia.Enabled = False
    TxtGiaFormaLegal.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivCodApuracao.EOF Or TblLivCodApuracao.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivCodApuracao WHERE Codigo = " + MSqlStr(TblLivCodApuracao("Codigo"))
    Set TblLivCodApuracaoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivCodApuracaoAux("Codigo"))) Then TxtCodigo = Trim(TblLivCodApuracaoAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblLivCodApuracaoAux("Nome"))) Then TxtNome = Trim(TblLivCodApuracaoAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblLivCodApuracaoAux("Status"))) Then TxtStatus = Trim(TblLivCodApuracaoAux("Status")) Else TxtStatus = "A"
    If Not (IsNull(TblLivCodApuracaoAux("FemFcp"))) Then TxtFemFcp = Trim(TblLivCodApuracaoAux("FemFcp")) Else TxtFemFcp = ""
    If Not (IsNull(TblLivCodApuracaoAux("Observacao"))) Then TxtObservacao = Trim(TblLivCodApuracaoAux("Observacao")) Else TxtObservacao = ""
    If Not (IsNull(TblLivCodApuracaoAux("GiaTp"))) Then TxtGiaTp = Trim(TblLivCodApuracaoAux("GiaTp")) Else TxtGiaTp = ""
    If Not (IsNull(TblLivCodApuracaoAux("GiaSubItem"))) Then TxtGiaSubItem = Trim(TblLivCodApuracaoAux("GiaSubItem")) Else TxtGiaSubItem = ""
    If Not (IsNull(TblLivCodApuracaoAux("GiaOcorrencia"))) Then TxtGiaOcorrencia = Trim(TblLivCodApuracaoAux("GiaOcorrencia")) Else TxtGiaOcorrencia = ""
    If Not (IsNull(TblLivCodApuracaoAux("GiaFormaLegal"))) Then TxtGiaFormaLegal = Trim(TblLivCodApuracaoAux("GiaFormaLegal")) Else TxtGiaFormaLegal = ""
    Codigo = TxtCodigo
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtCodigo <> "" Then
        LblNavegacao = TxtCodigo + " " + Left(TxtNome, 70)
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If (TxtGiaSubItem = "002.18" Or TxtGiaSubItem = "002.19" Or TxtGiaSubItem = "007.29" Or TxtGiaSubItem = "007.30") Then
        MsgBox "Os códigos 002.18, 002.19, 007.29 e 007.30 não podem ser vinculados nos códigos do Sped, pois os mesmos são especificos para centralização.", vbInformation, "Atenção !!!"
        TxtGiaSubItem.SetFocus
        Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Status": CpoTxt(NCpo) = TxtStatus: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "FemFcp": CpoTxt(NCpo) = TxtFemFcp: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nome": CpoTxt(NCpo) = UCase(TxtNome): CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = UCase(TxtObservacao): CpoMas(NCpo) = "A1024"
    NCpo = NCpo + 1: Cpo(NCpo) = "GiaTp": CpoTxt(NCpo) = UCase(TxtGiaTp): CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "GiaSubItem": CpoTxt(NCpo) = UCase(TxtGiaSubItem): CpoMas(NCpo) = "###.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "GiaOcorrencia": CpoTxt(NCpo) = UCase(TxtGiaOcorrencia): CpoMas(NCpo) = "A300"
    NCpo = NCpo + 1: Cpo(NCpo) = "GiaFormaLegal": CpoTxt(NCpo) = UCase(TxtGiaFormaLegal): CpoMas(NCpo) = "A300"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivCodApuracao WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivCodApuracao(" + Chr(13)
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
        SQL = "UPDATE LivCodApuracao SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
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
    If TxtCodigo = "" Then Exit Sub
    FocoPoint = False
    TxtCodigo = ""
    TxtNome = ""
    TxtStatus = ""
    TxtFemFcp = ""
    TxtObservacao = ""
    TxtGiaTp = ""
    TxtGiaSubItem = ""
    TxtGiaOcorrencia = ""
    TxtGiaFormaLegal = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
         If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
         If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
         If TxtStatus = "" Then TxtStatus.SetFocus: Exit Sub
        'If TxtFemFcp = "" Then TxtFemFcp.SetFocus: Exit Sub
        'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
        'If TxtGiaTp  = "" Then TxtGiaTp.SetFocus : Exit Sub1
        'If TxtGiaSubItem  = "" Then TxtGiaSubItem.SetFocus : Exit Sub
        'If TxtGiaOcorrencia  = "" Then TxtGiaOcorrencia.SetFocus : Exit Sub
        'If TxtGiaFormaLegal  = "" Then TxtGiaFormaLegal.SetFocus : Exit Sub
         If TxtGiaTp = "" And TxtGiaSubItem <> "" Then TxtGiaTp.SetFocus: Exit Sub
         If TxtGiaTp <> "" And TxtGiaSubItem = "" Then TxtGiaSubItem.SetFocus: Exit Sub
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
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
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
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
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
        OptNome.Visible = True
        OptCodigo.Visible = True
        Navega.Visible = True
        DoEvents
        OptNome.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "LivCodApuracao.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivCodApuracao"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivCodApuracao.Show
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
        If Codigo <> TxtCodigo Then
            SQL = "SELECT Codigo FROM CadLivCodApuracao WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblLivCodApuracao = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivCodApuracao.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
                TxtCodigo.SetFocus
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
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    '****************************************************************************************************************************
    Limpa_Campos
    '****************************************************************************************************************************
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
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
    TblLivCodApuracao.MoveFirst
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
    If TblLivCodApuracao.BOF Then Exit Sub
    TblLivCodApuracao.MovePrevious
    If TblLivCodApuracao.BOF Then Exit Sub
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
    If TblLivCodApuracao.EOF Then Exit Sub
    TblLivCodApuracao.MoveNext
    If TblLivCodApuracao.EOF Then Exit Sub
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
    TblLivCodApuracao.MoveLast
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
    Navega.SelStart = TblLivCodApuracao.AbsolutePosition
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
    TblLivCodApuracao.MoveFirst
    TblLivCodApuracao.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivCodApuracao"
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Codigo"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM LivCodApuracao"
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Codigo"))
    SQL = SQL + " ORDER BY Nome"
    Set TblLivCodApuracao = AbreTabela.SqlSELECT(SQL)
    TblLivCodApuracao.MoveFirst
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
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivCodApuracao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM LivCodApuracao"
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Codigo"))
    SQL = SQL + " ORDER BY Codigo"
    Set TblLivCodApuracao = AbreTabela.SqlSELECT(SQL)
    TblLivCodApuracao.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    If Opcao = "" Then Exit Sub
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodigo
        FrmGridLivCodApuracao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtCodigo = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    If Not (Len(TxtCodigo) = 8 Or Len(TxtCodigo) = 10) Then
        MsgBox "OBRIGATÓRIO 8 ou 10 DIGITOS", vbInformation, "Atenção !!!"
        TxtCodigo.SetFocus
        Exit Sub
    End If
    DispLblNavegacao
    SQL = "SELECT Codigo FROM LivCodApuracao WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblLivCodApuracao = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivCodApuracao.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
            Limpa_Campos
            TxtCodigo.SetFocus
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
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtStatus_GotFocus()
    TxtStatus.SelStart = 0
    TxtStatus.SelLength = Len(TxtStatus)
    TxtStatus.BackColor = &H80000016
End Sub
Private Sub TxtStatus_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtStatus_KeyPress(KeyAscii As Integer)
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
    If Not (KeyAscii = Asc("A") Or KeyAscii = Asc("I")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtStatus_LostFocus()
    TxtStatus.BackColor = &H80000005
End Sub
Private Sub TxtFemFcp_GotFocus()
    TxtFemFcp.SelStart = 0
    TxtFemFcp.SelLength = Len(TxtFemFcp)
    TxtFemFcp.BackColor = &H80000016
End Sub
Private Sub TxtFemFcp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFemFcp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtFemFcp_DblClick: KeyAscii = 0
End Sub
Private Sub TxtFemFcp_LostFocus()
    TxtFemFcp.BackColor = &H80000005
End Sub
Private Sub TxtFemFcp_DblClick()
    If Trim(TxtFemFcp) = "" Then TxtFemFcp = "X": Sendkeys "{TAB}": Exit Sub
    If TxtFemFcp = "X" Then TxtFemFcp = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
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
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtObservacao_GotFocus()
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtObservacao_LostFocus()
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub TxtGiaTp_GotFocus()
    TxtGiaTp.SelStart = 0
    TxtGiaTp.SelLength = Len(TxtGiaTp)
    TxtGiaTp.BackColor = &H80000016
End Sub
Private Sub TxtGiaTp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGiaTp_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGiaTp_LostFocus()
    TxtGiaTp.BackColor = &H80000005
    If TxtGiaTp <> "" Then
       Okk = False
       If TxtGiaTp = "2" Then MsgBox "Outros Débitos", vbInformation, "Atenção !!!": Okk = True
       If TxtGiaTp = "3" Then MsgBox "Estorno de Creditos", vbInformation, "Atenção !!!": Okk = True
       If TxtGiaTp = "7" Then MsgBox "Outros Creditos", vbInformation, "Atenção !!!": Okk = True
       If TxtGiaTp = "8" Then MsgBox "Estorno de Débitos", vbInformation, "Atenção !!!": Okk = True
       If TxtGiaTp = "9" Then MsgBox "Dedução", vbInformation, "Atenção !!!": Okk = True
       If Okk = False Then
          MsgBox "Código Inválido", vbExclamation, "Atenção !!!"
          TxtGiaTp.SetFocus
       End If
    End If
End Sub
Private Sub TxtGiaSubItem_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGiaSubItem.SelStart = 0
    TxtGiaSubItem.SelLength = Len(TxtGiaSubItem)
    TxtGiaSubItem.BackColor = &H80000016
End Sub
Private Sub TxtGiaSubItem_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGiaSubItem = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGiaSubItem
        FrmGridLivCodApuracaoGia.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGiaSubItem_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGiaSubItem_LostFocus()
    TxtGiaSubItem.BackColor = &H80000005
    MensStatusBar ""
    If TxtGiaSubItem <> "" Then
       TxtGiaSubItem = PFormat(TxtGiaSubItem, "###.##")
       DescricaoGiaSubItem
    End If
End Sub
Private Sub DescricaoGiaSubItem()
    If TxtGiaSubItem = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivCodApuracaoGia WHERE Codigo = " + MSqlStr(TxtGiaSubItem)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtGiaOcorrencia = TblCons("Ocorrencia")
        TxtGiaFormaLegal = TblCons("FormaLegal")
    Else
        TxtGiaOcorrencia = ""
        TxtGiaFormaLegal = ""
        If TxtGiaSubItem <> "" Then
            MsgBox "CodGiaSubItem Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtGiaSubItem = ""
            TxtGiaSubItem.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtGiaOcorrencia_GotFocus()
    TxtGiaOcorrencia.SelStart = 0
    TxtGiaOcorrencia.SelLength = Len(TxtGiaOcorrencia)
    TxtGiaOcorrencia.BackColor = &H80000016
End Sub
Private Sub TxtGiaOcorrencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGiaOcorrencia_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGiaOcorrencia_LostFocus()
    TxtGiaOcorrencia.BackColor = &H80000005
End Sub
Private Sub TxtGiaFormaLegal_GotFocus()
    TxtGiaFormaLegal.SelStart = 0
    TxtGiaFormaLegal.SelLength = Len(TxtGiaFormaLegal)
    TxtGiaFormaLegal.BackColor = &H80000016
End Sub
Private Sub TxtGiaFormaLegal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGiaFormaLegal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Botao_Gravar
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGiaFormaLegal_LostFocus()
    TxtGiaFormaLegal.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
