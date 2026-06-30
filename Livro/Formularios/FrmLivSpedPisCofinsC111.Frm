VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivSpedPisCofinsC111 
   Caption         =   "Cadastro do Registros 1010/C111/C489/C890-Processos Referênciados"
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
   Icon            =   "FrmLivSpedPisCofinsC111.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   90
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtNatureza 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10110
         MaxLength       =   2
         TabIndex        =   19
         Top             =   2100
         Width           =   360
      End
      Begin VB.TextBox TxtSentenca 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9280
         MaxLength       =   10
         TabIndex        =   23
         Top             =   2600
         Width           =   1200
      End
      Begin VB.TextBox TxtResumo 
         Height          =   585
         Left            =   1750
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   21
         Top             =   2520
         Width           =   5805
      End
      Begin VB.TextBox TxtVara 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7200
         MaxLength       =   2
         TabIndex        =   17
         Top             =   2100
         Width           =   360
      End
      Begin VB.TextBox TxtSecao 
         Height          =   315
         Left            =   1350
         MaxLength       =   50
         TabIndex        =   15
         Top             =   2100
         Width           =   4410
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   5
         TabIndex        =   2
         Top             =   700
         Width           =   600
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4290
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   39
         Top             =   700
         Width           =   420
      End
      Begin VB.TextBox TxtInicio 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   10
         TabIndex        =   6
         Top             =   1400
         Width           =   1200
      End
      Begin VB.TextBox TxtTermino 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4290
         MaxLength       =   10
         TabIndex        =   8
         Top             =   1400
         Width           =   1200
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   1350
         MaxLength       =   64
         TabIndex        =   4
         Top             =   1050
         Width           =   9200
      End
      Begin VB.TextBox TxtProcesso 
         Height          =   315
         Left            =   1350
         MaxLength       =   20
         TabIndex        =   10
         Top             =   1750
         Width           =   2400
      End
      Begin VB.TextBox TxtOrigem 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6500
         MaxLength       =   1
         TabIndex        =   12
         Top             =   1750
         Width           =   250
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   800
         Left            =   1750
         MaxLength       =   999
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   25
         Top             =   3500
         Width           =   8800
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   26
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
         TabIndex        =   27
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsC111.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   28
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsC111.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   29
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
         TabIndex        =   30
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsC111.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsC111.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   32
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivSpedPisCofinsC111.frx":2052
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   33
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   34
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11100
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
         Left            =   -150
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
               Picture         =   "FrmLivSpedPisCofinsC111.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsC111.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   36
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivSpedPisCofinsC111.frx":4A16
      End
      Begin VB.Label LblNatureza 
         AutoSize        =   -1  'True
         Caption         =   "&Natureza :"
         Height          =   210
         Left            =   8300
         TabIndex        =   18
         Top             =   2100
         Width           =   750
      End
      Begin VB.Label LblSentenca 
         AutoSize        =   -1  'True
         Caption         =   "&Sentença :"
         Height          =   210
         Left            =   8300
         TabIndex        =   22
         Top             =   2595
         Width           =   780
      End
      Begin VB.Label LblResumo 
         Caption         =   "&Descrição resumida dos efeitos tributário"
         Height          =   390
         Left            =   180
         TabIndex        =   20
         Top             =   2610
         Width           =   1605
      End
      Begin VB.Label LblVara 
         AutoSize        =   -1  'True
         Caption         =   "&Vara :"
         Height          =   210
         Left            =   6500
         TabIndex        =   16
         Top             =   2100
         Width           =   450
      End
      Begin VB.Label LblSecao 
         AutoSize        =   -1  'True
         Caption         =   "&Seção :"
         Height          =   210
         Left            =   180
         TabIndex        =   14
         Top             =   2100
         Width           =   555
      End
      Begin VB.Label LblOrigemCod 
         AutoSize        =   -1  'True
         Caption         =   "1-Justiça Federal  3-Receita Federal   9-Outros"
         ForeColor       =   &H000000FF&
         Height          =   210
         Left            =   7000
         TabIndex        =   13
         Top             =   1750
         Width           =   3390
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   180
         TabIndex        =   1
         Top             =   700
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   3510
         TabIndex        =   38
         Top             =   700
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4710
         TabIndex        =   40
         Top             =   700
         Width           =   5840
      End
      Begin VB.Label LblInicio 
         AutoSize        =   -1  'True
         Caption         =   "&Início :"
         Height          =   210
         Left            =   180
         TabIndex        =   5
         Top             =   1400
         Width           =   450
      End
      Begin VB.Label LblTermino 
         AutoSize        =   -1  'True
         Caption         =   "&Término :"
         Height          =   210
         Left            =   3510
         TabIndex        =   7
         Top             =   1400
         Width           =   660
      End
      Begin VB.Label LblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "&Descrição :"
         Height          =   210
         Left            =   180
         TabIndex        =   3
         Top             =   1050
         Width           =   825
      End
      Begin VB.Label LblProcesso 
         AutoSize        =   -1  'True
         Caption         =   "&Processo :"
         Height          =   210
         Left            =   180
         TabIndex        =   9
         Top             =   1750
         Width           =   780
      End
      Begin VB.Label LblOrigem 
         AutoSize        =   -1  'True
         Caption         =   "&Origem :"
         Height          =   210
         Left            =   5600
         TabIndex        =   11
         Top             =   1750
         Width           =   600
      End
      Begin VB.Label LblObservacao 
         AutoSize        =   -1  'True
         Caption         =   "&Observação :"
         Height          =   210
         Left            =   180
         TabIndex        =   24
         Top             =   3500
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
         TabIndex        =   37
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   35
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
Attribute VB_Name = "FrmLivSpedPisCofinsC111"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofinsC111 As Recordset
Dim TblLivSpedPisCofinsC111Aux As Recordset
Dim Registro As String
Private ToolTip As cTooltip
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Ativa_Botao
    '****************************************************************************************************************************
    Dim ToolTipFont                                                            As New StdFont
    Dim Ms                                                                     As String
    '****************************************************************************************************************************
    ToolTipFont.Name = "Courier New"
    ToolTipFont.Size = 8
    Set ToolTip = New cTooltip
    '****************************************************************************************************************************
    With ToolTip
        .Create Me.hwnd
        .MaxWidth = 600
        .VisibleTime = 10000
        .DelayTime = 500
        Ms = ""
        Ms = Ms + "01-Decisão judicial transitada em julgado,a favor da pessoa jurídica." + vbCrLf
        Ms = Ms + "02-Decisão judicial não transitada em julgado,a favor da pessoa jurídica." + vbCrLf
        Ms = Ms + "03-Decisão judicial oriunda de liminar em mandado de segurança." + vbCrLf
        Ms = Ms + "04-Decisão judicial oriunda de liminar em medida cautelar." + vbCrLf
        Ms = Ms + "05-Decisão judicial oriunda de antecipação de tutela." + vbCrLf
        Ms = Ms + "06-Decisão judicial vinculada a depósito administrativo ou judicial em montante integral." + vbCrLf
        Ms = Ms + "07-Medida judicial em que a pessoa jurídica não é o autor." + vbCrLf
        Ms = Ms + "08-Súmula vinculante aprovada pelo STF ou STJ." + vbCrLf
        Ms = Ms + "09-Decisão judicial oriunda de liminar em mandado de segurança coletivo." + vbCrLf
        Ms = Ms + "99-Outros."
        .AddControl TxtNatureza, Ms
        Set .Font = ToolTipFont
    End With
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
    TxtInicio.Enabled = True
    TxtTermino.Enabled = True
    TxtDescricao.Enabled = True
    TxtProcesso.Enabled = True
    TxtSecao.Enabled = True
    TxtVara.Enabled = True
    TxtNatureza.Enabled = True
    TxtResumo.Enabled = True
    TxtOrigem.Enabled = True
    TxtSentenca.Enabled = True
    TxtObservacao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtInicio.Enabled = False
    TxtTermino.Enabled = False
    TxtDescricao.Enabled = False
    TxtProcesso.Enabled = False
    TxtSecao.Enabled = False
    TxtVara.Enabled = False
    TxtNatureza.Enabled = False
    TxtResumo.Enabled = False
    TxtOrigem.Enabled = False
    TxtSentenca.Enabled = False
    TxtObservacao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofinsC111.EOF Or TblLivSpedPisCofinsC111.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivSpedPisCofinsC111 WHERE Registro = " + MSqlStr(TblLivSpedPisCofinsC111("Registro"))
    Set TblLivSpedPisCofinsC111Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofinsC111Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofinsC111Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Inicio"))) Then TxtInicio = Trim(TblLivSpedPisCofinsC111Aux("Inicio")) Else TxtInicio = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Termino"))) Then TxtTermino = Trim(TblLivSpedPisCofinsC111Aux("Termino")) Else TxtTermino = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Descricao"))) Then TxtDescricao = Trim(TblLivSpedPisCofinsC111Aux("Descricao")) Else TxtDescricao = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Processo"))) Then TxtProcesso = Trim(TblLivSpedPisCofinsC111Aux("Processo")) Else TxtProcesso = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Secao"))) Then TxtSecao = Trim(TblLivSpedPisCofinsC111Aux("Secao")) Else TxtSecao = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Vara"))) Then TxtVara = Trim(TblLivSpedPisCofinsC111Aux("Vara")) Else TxtVara = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Natureza"))) Then TxtNatureza = Trim(TblLivSpedPisCofinsC111Aux("Natureza")) Else TxtNatureza = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Resumo"))) Then TxtResumo = Trim(TblLivSpedPisCofinsC111Aux("Resumo")) Else TxtResumo = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Origem"))) Then TxtOrigem = Trim(TblLivSpedPisCofinsC111Aux("Origem")) Else TxtOrigem = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Sentenca"))) Then TxtSentenca = Trim(TblLivSpedPisCofinsC111Aux("Sentenca")) Else TxtSentenca = ""
    If Not (IsNull(TblLivSpedPisCofinsC111Aux("Observacao"))) Then TxtObservacao = Trim(TblLivSpedPisCofinsC111Aux("Observacao")) Else TxtObservacao = ""
    DescricaoEmpresa
    Registro = TxtRegistro
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
       LblNavegacao = TxtRegistro + " " + TxtDescricao
       LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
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
   NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "#####"
   NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
   NCpo = NCpo + 1: Cpo(NCpo) = "Inicio": CpoTxt(NCpo) = TxtInicio: CpoMas(NCpo) = "##/##/####"
   NCpo = NCpo + 1: Cpo(NCpo) = "Termino": CpoTxt(NCpo) = TxtTermino: CpoMas(NCpo) = "##/##/####"
   NCpo = NCpo + 1: Cpo(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A64"
   NCpo = NCpo + 1: Cpo(NCpo) = "Processo": CpoTxt(NCpo) = TxtProcesso: CpoMas(NCpo) = "A20"
   NCpo = NCpo + 1: Cpo(NCpo) = "Secao": CpoTxt(NCpo) = TxtSecao: CpoMas(NCpo) = "A50"
   NCpo = NCpo + 1: Cpo(NCpo) = "Vara": CpoTxt(NCpo) = TxtVara: CpoMas(NCpo) = "A2"
   NCpo = NCpo + 1: Cpo(NCpo) = "Natureza": CpoTxt(NCpo) = TxtNatureza: CpoMas(NCpo) = "##"
   NCpo = NCpo + 1: Cpo(NCpo) = "Resumo": CpoTxt(NCpo) = TxtResumo: CpoMas(NCpo) = "A100"
   NCpo = NCpo + 1: Cpo(NCpo) = "Origem": CpoTxt(NCpo) = TxtOrigem: CpoMas(NCpo) = "A1"
   NCpo = NCpo + 1: Cpo(NCpo) = "Sentenca": CpoTxt(NCpo) = TxtSentenca: CpoMas(NCpo) = "##/##/####"
   NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = TxtObservacao: CpoMas(NCpo) = "A999"
   If Opcao = "E" Then
       Screen.MousePointer = vbHourglass
       SQL = "DELETE LivSpedPisCofinsC111 WHERE Registro = " + MSqlStr(TxtRegistro)
       On Error GoTo Integridade
       AbreTabela.SqlSELECT (SQL)
       Screen.MousePointer = 0
       GoTo ExitSub
   End If
   If Opcao = "I" Then
       Screen.MousePointer = vbHourglass
       SQL = "INSERT INTO LivSpedPisCofinsC111(" + Chr(13)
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
       SQL = "UPDATE LivSpedPisCofinsC111 SET " + Chr(13)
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
   On Error GoTo 0
   Screen.MousePointer = 0
   If Left(Err.Description, 9) = "ORA-02292" Then
       MsErr = UCase(CStr(Mid(Err.Description, 11)))
       Ms = Mid(MsErr, InStr(MsErr, "("))
       MsgBox Ms, vbCritical, "Atenção!"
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
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtInicio = ""
    TxtTermino = ""
    TxtDescricao = ""
    TxtProcesso = ""
    TxtSecao = ""
    TxtVara = ""
    TxtNatureza = ""
    TxtResumo = ""
    TxtOrigem = ""
    TxtSentenca = ""
    TxtObservacao = ""
    LblEmpresaDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
   '****************************************************************************************************************************
   'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
   'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
   'If TxtInicio  = "" Then TxtInicio.SetFocus : Exit Sub
   'If TxtTermino  = "" Then TxtTermino.SetFocus : Exit Sub
   'If TxtDescricao  = "" Then TxtDescricao.SetFocus : Exit Sub
   'If TxtProcesso  = "" Then TxtProcesso.SetFocus : Exit Sub
   'If TxtSecao  = "" Then TxtSecao.SetFocus : Exit Sub
   'If TxtVara  = "" Then TxtVara.SetFocus : Exit Sub
   'If TxtNatureza  = "" Then TxtNatureza.SetFocus : Exit Sub
   'If TxtResumo  = "" Then TxtResumo.SetFocus : Exit Sub
   'If TxtOrigem  = "" Then TxtOrigem.SetFocus : Exit Sub
   'If TxtSentenca  = "" Then TxtSentenca.SetFocus : Exit Sub
   'If TxtObservacao  = "" Then TxtObservacao.SetFocus : Exit Sub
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
   If Button.Key = "CmdIncluir" Then
       Opcao = "I"
       Desativa_Botao
       Gravar.Caption = "&Incluir"
       Gravar.Enabled = False
       '****************************************************************************************************************************
       CmdOkEfetivar.Visible = True
       '****************************************************************************************************************************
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
       '****************************************************************************************************************************
       CmdOkEfetivar.Visible = True
       '****************************************************************************************************************************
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
      Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofinsC111.Rpt"
      If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
      Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofinsC111"
      Imprimir.Action = 1
      Screen.MousePointer = 0
      Exit Sub
   End If
   If Button.Key = "CmdGrid" Then
       FrmGridLivSpedPisCofinsC111.Show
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
             SQL = "SELECT Registro FROM LivSpedPisCofinsC111 WHERE Registro = " + MSqlStr(TxtRegistro)
             Set TblLivSpedPisCofinsC111 = AbreTabela.SqlSELECT(SQL)
             If Not (TblLivSpedPisCofinsC111.EOF) Then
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
    '--------------------------------------------------------------
    'Desmarcar para Manter os Dados na Inclusão
    'If Opcao <> "I" Then
        Limpa_Campos
    'End If
    '--------------------------------------------------------------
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
    TblLivSpedPisCofinsC111.MoveFirst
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
    If TblLivSpedPisCofinsC111.BOF Then Exit Sub
    TblLivSpedPisCofinsC111.MovePrevious
    If TblLivSpedPisCofinsC111.BOF Then Exit Sub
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
    If TblLivSpedPisCofinsC111.EOF Then Exit Sub
    TblLivSpedPisCofinsC111.MoveNext
    If TblLivSpedPisCofinsC111.EOF Then Exit Sub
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
    TblLivSpedPisCofinsC111.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofinsC111.AbsolutePosition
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
    TblLivSpedPisCofinsC111.MoveFirst
    TblLivSpedPisCofinsC111.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
   Screen.MousePointer = vbHourglass
   Limpa_Campos
   On Error Resume Next
   Navega.Min = 0
   SQL = "SELECT Count(*) FROM LivSpedPisCofinsC111"
   SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   Set TblCons = AbreTabela.SqlSELECT(SQL)
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '****************************************************************************************************************************
   SQL = "SELECT Registro FROM LivSpedPisCofinsC111"
   SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   SQL = SQL + " ORDER BY Registro"
   Set TblLivSpedPisCofinsC111 = AbreTabela.SqlSELECT(SQL)
   TblLivSpedPisCofinsC111.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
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
   SQL = "SELECT Count(*) FROM LivSpedPisCofinsC111"
   Set TblCons = AbreTabela.SqlSELECT(SQL)
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '****************************************************************************************************************************
   SQL = "SELECT Registro FROM LivSpedPisCofinsC111"
   SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   SQL = SQL + " ORDER BY Empresa"
   Set TblLivSpedPisCofinsC111 = AbreTabela.SqlSELECT(SQL)
   TblLivSpedPisCofinsC111.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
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
            SQL = SQL + "  FROM LivSpedPisCofinsC111" + Chr(13)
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
            SQL = "SELECT MAX(Registro) FROM LivSpedPisCofinsC111 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblConsReg = AbreTabela.SqlSELECT(SQL)
            TxtRegistro = MFormat(MVal(TblConsReg(0)) + 1, "#####")
            Set TblConsReg = Nothing
            TxtRegistro = TblWorkEmp("Empresa") + Mid(TxtRegistro, 3)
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
       FrmGridLivSpedPisCofinsC111.Show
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
    TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "#####"), 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivSpedPisCofinsC111 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofinsC111 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofinsC111.EOF) Then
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
Private Sub TxtInicio_GotFocus()
    If TxtRegistro <> "" And (TxtInicio = "" Or Val(TxtInicio) = 0) Then
           TxtInicio = CStr(TblWorkEmp("Data"))
    End If
    TxtInicio.SelStart = 0
    TxtInicio.SelLength = Len(TxtInicio)
    TxtInicio.BackColor = &H80000016
End Sub
Private Sub TxtInicio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInicio_KeyPress(KeyAscii As Integer)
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
Private Sub TxtInicio_LostFocus()
    TxtInicio.BackColor = &H80000005
    If Len(TxtInicio) <> 0 Then
        Set Foco = Me.TxtInicio
        TxtInicio = MFormat(TxtInicio, "##/##/####")
    End If
End Sub
Private Sub TxtTermino_GotFocus()
    If TxtRegistro <> "" And (TxtTermino = "" Or Val(TxtTermino) = 0) Then
           TxtTermino = "31/12/" + Format(TblWorkEmp("Data"), "YYYY")
    End If
    TxtTermino.SelStart = 0
    TxtTermino.SelLength = Len(TxtTermino)
    TxtTermino.BackColor = &H80000016
End Sub
Private Sub TxtTermino_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTermino_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTermino_LostFocus()
    TxtTermino.BackColor = &H80000005
    If Len(TxtTermino) <> 0 Then
        Set Foco = Me.TxtTermino
        TxtTermino = MFormat(TxtTermino, "##/##/####")
    End If
End Sub
Private Sub TxtDescricao_GotFocus()
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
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
       KeyAscii = 0
     Sendkeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
    DispLblNavegacao
End Sub
Private Sub TxtProcesso_GotFocus()
    TxtProcesso.SelStart = 0
    TxtProcesso.SelLength = Len(TxtProcesso)
    TxtProcesso.BackColor = &H80000016
End Sub
Private Sub TxtProcesso_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtProcesso_KeyPress(KeyAscii As Integer)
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
Private Sub TxtProcesso_LostFocus()
    TxtProcesso.BackColor = &H80000005
End Sub
Private Sub TxtSecao_GotFocus()
    TxtSecao.SelStart = 0
    TxtSecao.SelLength = Len(TxtSecao)
    TxtSecao.BackColor = &H80000016
End Sub
Private Sub TxtSecao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSecao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSecao_LostFocus()
    TxtSecao.BackColor = &H80000005
End Sub
Private Sub TxtVara_GotFocus()
    TxtVara.SelStart = 0
    TxtVara.SelLength = Len(TxtVara)
    TxtVara.BackColor = &H80000016
End Sub
Private Sub TxtVara_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVara_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVara_LostFocus()
    TxtVara.BackColor = &H80000005
End Sub
Private Sub TxtNatureza_GotFocus()
    TxtNatureza.SelStart = 0
    TxtNatureza.SelLength = Len(TxtNatureza)
    TxtNatureza.BackColor = &H80000016
End Sub
Private Sub TxtNatureza_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNatureza_KeyPress(KeyAscii As Integer)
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
Private Sub TxtNatureza_LostFocus()
    TxtNatureza.BackColor = &H80000005
    If Len(TxtNatureza) <> 0 Then
        TxtNatureza = MFormat(TxtNatureza, "##")
        If TxtNatureza = "99" Then Exit Sub
        If TxtNatureza < "01" Or TxtNatureza > "09" Then TxtNatureza.SetFocus
    End If
End Sub
Private Sub TxtResumo_GotFocus()
    TxtResumo.SelStart = 0
    TxtResumo.SelLength = Len(TxtResumo)
    TxtResumo.BackColor = &H80000016
End Sub
Private Sub TxtResumo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtResumo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtResumo_LostFocus()
    TxtResumo.BackColor = &H80000005
End Sub
Private Sub TxtOrigem_GotFocus()
    TxtOrigem.SelStart = 0
    TxtOrigem.SelLength = Len(TxtOrigem)
    TxtOrigem.BackColor = &H80000016
End Sub
Private Sub TxtOrigem_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtOrigem_KeyPress(KeyAscii As Integer)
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
    If Not (KeyAscii = Asc("1") Or KeyAscii = Asc("3") Or KeyAscii = Asc("9")) Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtOrigem_LostFocus()
    TxtOrigem.BackColor = &H80000005
End Sub
Private Sub TxtSentenca_GotFocus()
    If TxtRegistro <> "" And (TxtSentenca = "" Or Val(TxtSentenca) = 0) Then
           TxtSentenca = MDataPri(TblWorkEmp("Data"))
    End If
    TxtSentenca.SelStart = 0
    TxtSentenca.SelLength = Len(TxtSentenca)
    TxtSentenca.BackColor = &H80000016
End Sub
Private Sub TxtSentenca_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
   If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSentenca_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSentenca_LostFocus()
    TxtSentenca.BackColor = &H80000005
    If Len(TxtSentenca) <> 0 Then
        Set Foco = Me.TxtSentenca
        TxtSentenca = MFormat(TxtSentenca, "##/##/####")
    End If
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
