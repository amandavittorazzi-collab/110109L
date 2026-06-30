VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContCaf 
   Caption         =   "Cadastro de Vinculos de Eventos Patrimônio x Contabilidade"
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
   Icon            =   "FrmContCaf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   90
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtTipoMovimentoDepr 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   25
         Top             =   4100
         Width           =   600
      End
      Begin VB.TextBox TxtDebiteDepr 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   7
         TabIndex        =   19
         Top             =   3400
         Width           =   840
      End
      Begin VB.TextBox TxtCrediteDepr 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   7
         TabIndex        =   22
         Top             =   3750
         Width           =   840
      End
      Begin VB.TextBox TxtCrediteCorr 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   7
         TabIndex        =   12
         Top             =   1650
         Width           =   840
      End
      Begin VB.TextBox TxtClasse 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   2
         Top             =   250
         Width           =   420
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   5
         Top             =   600
         Width           =   420
      End
      Begin VB.TextBox TxtDebiteCorr 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   7
         TabIndex        =   9
         Top             =   1300
         Width           =   840
      End
      Begin VB.TextBox TxtTipoMovimentoCorr 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1450
         MaxLength       =   3
         TabIndex        =   15
         Top             =   2000
         Width           =   600
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   27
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
         TabIndex        =   28
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCaf.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   29
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCaf.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   30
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
         TabIndex        =   31
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCaf.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   32
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContCaf.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   33
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContCaf.frx":2052
      End
      Begin VB.OptionButton OptClasse 
         Caption         =   "Classe"
         Height          =   195
         Left            =   5535
         TabIndex        =   34
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   195
         Left            =   7360
         TabIndex        =   35
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10620
         Top             =   3840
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
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10740
         Top             =   120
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
               Picture         =   "FrmContCaf.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContCaf.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DEPRECIAÇÃO"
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
         Height          =   315
         Left            =   1450
         TabIndex        =   17
         Top             =   3050
         Width           =   6750
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CORREÇÃO"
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
         Height          =   315
         Left            =   1450
         TabIndex        =   7
         Top             =   950
         Width           =   6750
      End
      Begin VB.Label LblTipoMovimentoDeprDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   1000
         Left            =   2050
         TabIndex        =   26
         Top             =   4100
         Width           =   6120
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Movimento:"
         Height          =   315
         Left            =   250
         TabIndex        =   24
         Top             =   4100
         Width           =   1155
      End
      Begin VB.Label LblDebiteDeprDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2300
         TabIndex        =   20
         Top             =   3400
         Width           =   5895
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "&Debite :"
         Height          =   315
         Left            =   250
         TabIndex        =   18
         Top             =   3400
         Width           =   540
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Credite :"
         Height          =   315
         Left            =   250
         TabIndex        =   21
         Top             =   3750
         Width           =   600
      End
      Begin VB.Label LblCrediteDeprDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2300
         TabIndex        =   23
         Top             =   3750
         Width           =   5895
      End
      Begin VB.Label LblCrediteCorrDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2300
         TabIndex        =   13
         Top             =   1650
         Width           =   5895
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Credite :"
         Height          =   315
         Left            =   250
         TabIndex        =   11
         Top             =   1650
         Width           =   600
      End
      Begin VB.Label LblClasseDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1890
         TabIndex        =   3
         Top             =   250
         Width           =   6330
      End
      Begin VB.Label LblEvento 
         AutoSize        =   -1  'True
         Caption         =   "&Classe :"
         Height          =   315
         Left            =   250
         TabIndex        =   1
         Top             =   250
         Width           =   585
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   315
         Left            =   250
         TabIndex        =   4
         Top             =   600
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1890
         TabIndex        =   6
         Top             =   600
         Width           =   6330
      End
      Begin VB.Label LblDebiteCorr 
         AutoSize        =   -1  'True
         Caption         =   "&Debite :"
         Height          =   315
         Left            =   255
         TabIndex        =   8
         Top             =   1300
         Width           =   540
      End
      Begin VB.Label LblDebiteCorrDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2300
         TabIndex        =   10
         Top             =   1300
         Width           =   5895
      End
      Begin VB.Label LblCredite 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Movimento:"
         Height          =   315
         Left            =   250
         TabIndex        =   14
         Top             =   2000
         Width           =   1155
      End
      Begin VB.Label LblTipoMovimentoCorrDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   1000
         Left            =   2050
         TabIndex        =   16
         Top             =   2000
         Width           =   6120
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   36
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
Attribute VB_Name = "FrmContCaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblContCaf As Recordset
Dim TblContCafAux As Recordset
Dim Classe As String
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
    OptClasse.Visible = False
    OptEmpresa.Visible = False
    OptClasse.Value = False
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
    TxtClasse.Enabled = True
    TxtEmpresa.Enabled = True
    TxtDebiteCorr.Enabled = True
    TxtCrediteCorr.Enabled = True
    TxtTipoMovimentoCorr.Enabled = True
    TxtDebiteDepr.Enabled = True
    TxtCrediteDepr.Enabled = True
    TxtTipoMovimentoDepr.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtClasse.Enabled = False
    TxtEmpresa.Enabled = False
    TxtDebiteCorr.Enabled = False
    TxtCrediteCorr.Enabled = False
    TxtTipoMovimentoCorr.Enabled = False
    TxtDebiteDepr.Enabled = False
    TxtCrediteDepr.Enabled = False
    TxtTipoMovimentoDepr.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM ContCaf WHERE Classe = " + AspTip + TblContCaf("Classe") + AspTip
    Set TblContCafAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContCafAux("Classe"))) Then TxtClasse = Trim(TblContCafAux("Classe")) Else TxtClasse = ""
    If Not (IsNull(TblContCafAux("Empresa"))) Then TxtEmpresa = Trim(TblContCafAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContCafAux("DebiteCorr"))) Then TxtDebiteCorr = Trim(TblContCafAux("DebiteCorr")) Else TxtDebiteCorr = ""
    If Not (IsNull(TblContCafAux("CrediteCorr"))) Then TxtCrediteCorr = Trim(TblContCafAux("CrediteCorr")) Else TxtCrediteCorr = ""
    If Not (IsNull(TblContCafAux("TipoMovimentoCorr"))) Then TxtTipoMovimentoCorr = Trim(TblContCafAux("TipoMovimentoCorr")) Else TxtTipoMovimentoCorr = ""
    If Not (IsNull(TblContCafAux("DebiteDepr"))) Then TxtDebiteDepr = Trim(TblContCafAux("DebiteDepr")) Else TxtDebiteDepr = ""
    If Not (IsNull(TblContCafAux("CrediteDepr"))) Then TxtCrediteDepr = Trim(TblContCafAux("CrediteDepr")) Else TxtCrediteDepr = ""
    If Not (IsNull(TblContCafAux("TipoMovimentoDepr"))) Then TxtTipoMovimentoDepr = Trim(TblContCafAux("TipoMovimentoDepr")) Else TxtTipoMovimentoDepr = ""
    DescricaoClasse
    DescricaoEmpresa
    DescricaoDebiteCorr
    DescricaoCrediteCorr
    DescricaoTipoMovimentoCorr
    DescricaoDebiteDepr
    DescricaoCrediteDepr
    DescricaoTipoMovimentoDepr
    Classe = TxtClasse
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Classe": CpoTxt(NCpo) = TxtClasse: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebiteCorr": CpoTxt(NCpo) = TxtDebiteCorr: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrediteCorr": CpoTxt(NCpo) = TxtCrediteCorr: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoCorr": CpoTxt(NCpo) = TxtTipoMovimentoCorr: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "DebiteDepr": CpoTxt(NCpo) = TxtDebiteDepr: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "CrediteDepr": CpoTxt(NCpo) = TxtCrediteDepr: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoDepr": CpoTxt(NCpo) = TxtTipoMovimentoDepr: CpoMas(NCpo) = "###"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContCaf WHERE Classe=" + AspTip + TxtClasse + AspTip
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        SQL = "SELECT Max(Classe) FROM ContCaf"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxClasse = 0
        If Not (TblCons.EOF) Then MaxClasse = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = "SELECT * FROM ContCaf WHERE Classe = " + AspTip + TxtClasse + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(TxtClasse) < Val(MaxClasse) Then TxtClasse = MaxClasse
            TxtClasse = CStr(Val(TxtClasse) + 1)
            MascTip = "##": MascCpo = TxtClasse: Mascara: TxtClasse = MascRet
            CpoTxt(1) = TxtClasse
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO ContCaf(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(Trim(MascRet))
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
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE ContCaf SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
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
        SQL = SQL + Chr(13) + "WHERE Classe=" + AspTip + Classe + AspTip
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
    TxtClasse = ""
    LblClasseDescricao.Caption = ""
    TxtEmpresa = ""
    LblEmpresaDescricao.Caption = ""
    TxtDebiteCorr = ""
    LblDebiteCorrDescricao.Caption = ""
    TxtCrediteCorr = ""
    LblCrediteCorrDescricao.Caption = ""
    TxtTipoMovimentoCorr = ""
    LblTipoMovimentoCorrDescricao.Caption = ""
    TxtDebiteDepr = ""
    LblDebiteDeprDescricao.Caption = ""
    TxtCrediteDepr = ""
    LblCrediteDeprDescricao.Caption = ""
    TxtTipoMovimentoDepr = ""
    LblTipoMovimentoDeprDescricao.Caption = ""
    FocoPoint = False
    TxtClasse.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        'If TxtClasse  = "" Then TxtClasse.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtDebiteCorr  = "" Then TxtDebiteCorr.SetFocus : Exit Sub
        'If TxtCrediteCorr  = "" Then TxtCrediteCorr.SetFocus : Exit Sub
        If TxtTipoMovimentoCorr = "" Then TipoMovimentoCorr = "000"
        'If TxtDebiteDepr  = "" Then TxtDebiteDepr.SetFocus : Exit Sub
        'If TxtCrediteDepr  = "" Then TxtCrediteDepr.SetFocus : Exit Sub
        If TxtTipoMovimentoDepr = "" Then TipoMovimentoDepr = "000"
        '************************************************************************************************************************
        If Opcao <> "C" Then
            Gravar.Enabled = True
            Gravar.SetFocus
        End If
End Sub

Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        DoEvents
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        DoEvents
        TxtClasse.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtClasse.SetFocus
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
        OptClasse.Visible = True
        OptEmpresa.Visible = True
        Navega.Visible = True
        DoEvents
        OptClasse.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContCaf.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContCaf"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContCaf.Show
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
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Classe <> TxtClasse Then
            SQL = "SELECT Classe FROM ContCaf WHERE Classe = " + AspTip + TxtClasse + AspTip
            Set TblContCaf = AbreTabela.SqlSELECT(SQL)
            If Not (TblContCaf.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtClasse.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    'OptClasse_Click
    'Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
10
    Gravar.Enabled = False
    TxtClasse.SetFocus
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
    TblContCaf.MoveFirst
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
    If TblContCaf.BOF Then Exit Sub
    TblContCaf.MovePrevious
    If TblContCaf.BOF Then Exit Sub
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
    If TblContCaf.EOF Then Exit Sub
    TblContCaf.MoveNext
    If TblContCaf.EOF Then Exit Sub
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
    TblContCaf.MoveLast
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
    Navega.SelStart = TblContCaf.AbsolutePosition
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
    TblContCaf.MoveFirst
    TblContCaf.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptClasse_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContCaf"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Classe FROM ContCaf ORDER BY Classe"
    Set TblContCaf = AbreTabela.SqlSELECT(SQL)
    TblContCaf.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptClasse_KeyPress(KeyAscii As Integer)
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
    SQL = "SELECT Count(*) FROM ContCaf"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Classe FROM ContCaf ORDER BY Empresa"
    Set TblContCaf = AbreTabela.SqlSELECT(SQL)
    TblContCaf.MoveFirst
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
Private Sub TxtClasse_GotFocus()
    If Opcao = "" Then Exit Sub
    MensStatusBar "[F1]-Grid   [F5]-Caf"
    TxtClasse.SelStart = 0
    TxtClasse.SelLength = Len(TxtClasse)
    TxtClasse.BackColor = &H80000016
End Sub
Private Sub TxtClasse_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtClasse = ""
        FocoPoint = True
        Set Foco = Me.TxtClasse
        FrmGridContCaf.Show
    End If
    If KeyCode = vbKeyF5 Then
        TxtClasse = ""
        FocoPoint = True
        Set Foco = Me.TxtClasse
        FrmGridCafClasse.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtClasse_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("P") Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtClasse_LostFocus()
    TxtClasse.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtClasse = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtClasse = "" Then Exit Sub
    If Left(TxtClasse, 1) <> "P" Then MascTip = "##": MascCpo = TxtClasse: Mascara: TxtClasse = MascRet
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    SQL = "SELECT * FROM CafClasse WHERE Codigo = " + AspTip + TxtClasse + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        MsgBox "Classe Não Cadastrado no Patrimônio", vbInformation, "Atenção"
        Limpa_Campos
        TxtClasse.SetFocus
        Exit Sub
    End If
    LblClasseDescricao = TblCons("Nome")
    Set TblCons = Nothing
    SQL = "SELECT Classe FROM ContCaf WHERE Classe = " + AspTip + TxtClasse + AspTip
    Set TblContCaf = AbreTabela.SqlSELECT(SQL)
    If Not (TblContCaf.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtClasse.SetFocus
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
            TxtClasse.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub DescricaoClasse()
    SQL = "SELECT * FROM CafClasse WHERE Codigo = " + AspTip + TxtClasse + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then LblClasseDescricao = TblCons("Nome")
    Set TblCons = Nothing
     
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
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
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
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    Else
        LblEmpresaDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtEmpresa.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtDebiteCorr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDebiteCorr.SelStart = 0
    TxtDebiteCorr.SelLength = Len(TxtDebiteCorr)
    TxtDebiteCorr.BackColor = &H80000016
End Sub
Private Sub TxtDebiteCorr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDebiteCorr = ""
        FocoPoint = True
        Set Foco = Me.TxtDebiteCorr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebiteCorr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebiteCorr_LostFocus()
    TxtDebiteCorr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDebiteCorr) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDebiteCorr: Mascara: TxtDebiteCorr = MascRet
        DescricaoDebiteCorr
    End If
End Sub
Private Sub DescricaoDebiteCorr()
    If TxtDebiteCorr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtDebiteCorr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDebiteCorrDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
        If TblCons("Elementar") <> "E" Then
            MsgBox "DebiteCorr Não é Elementar", vbExclamation, "Atenção"
            TxtDebiteCorr = ""
            TxtDebiteCorr.SetFocus
            Exit Sub
        End If
    Else
        LblDebiteCorrDescricao.Caption = ""
        If TxtDebiteCorr <> "" Then
            MsgBox "DebiteCorr Não Cadastrado", vbExclamation, "Atenção"
            TxtDebiteCorr = ""
            TxtDebiteCorr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCrediteCorr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCrediteCorr.SelStart = 0
    TxtCrediteCorr.SelLength = Len(TxtCrediteCorr)
    TxtCrediteCorr.BackColor = &H80000016
End Sub
Private Sub TxtCrediteCorr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCrediteCorr = ""
        FocoPoint = True
        Set Foco = Me.TxtCrediteCorr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrediteCorr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrediteCorr_LostFocus()
    TxtCrediteCorr.BackColor = &H80000005
    If TxtDebiteCorr = "" Or TxtCrediteCorr = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtCrediteCorr) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtCrediteCorr: Mascara: TxtCrediteCorr = MascRet
        DescricaoCrediteCorr
    End If
    If TxtDebiteCorr = TxtCrediteCorr And TxtDebiteCorr <> "00000-0" Then
        MsgBox "Não pode ser a mesma Conta", vbExclamation, "Atenção"
        TxtDebiteCorr.SetFocus
    End If
End Sub
Private Sub DescricaoCrediteCorr()
    If TxtCrediteCorr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtCrediteCorr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCrediteCorrDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
        If TblCons("Elementar") <> "E" Then
            MsgBox "CrediteCorr Não é Elementar", vbExclamation, "Atenção"
            TxtCrediteCorr = ""
            TxtCrediteCorr.SetFocus
            Exit Sub
        End If
    Else
        LblCrediteCorrDescricao.Caption = ""
        If TxtCrediteCorr <> "" Then
            MsgBox "CrediteCorr Não Cadastrado", vbExclamation, "Atenção"
            TxtCrediteCorr = ""
            TxtCrediteCorr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoMovimentoCorr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimentoCorr.SelStart = 0
    TxtTipoMovimentoCorr.SelLength = Len(TxtTipoMovimentoCorr)
    TxtTipoMovimentoCorr.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimentoCorr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimentoCorr = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimentoCorr
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimentoCorr_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTipoMovimentoCorr_LostFocus()
    TxtTipoMovimentoCorr.BackColor = &H80000005
    If TxtTipoMovimentoCorr = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtTipoMovimentoCorr) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimentoCorr: Mascara: TxtTipoMovimentoCorr = MascRet
        DescricaoTipoMovimentoCorr
    End If
End Sub
Private Sub DescricaoTipoMovimentoCorr()
    If TxtTipoMovimentoCorr = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimentoCorr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Ms = TblCons("Nome")
        CtaDeb = ""
        CtaCre = ""
        If TxtTipoMovimentoCorr <> "000" Then
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Debite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaDeb = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Credite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaCre = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           Ms = Ms + vbCrLf + Right(TblCons("Debite"), 7) + " " + TblCons("Debite") + " " + CtaDeb + vbCrLf + Right(TblCons("Credite"), 7) + " " + TblCons("Credite") + " " + CtaCre
        End If
        LblTipoMovimentoCorrDescricao.Caption = Ms
    Else
        LblTipoMovimentoCorrDescricao.Caption = ""
        If TxtTipoMovimentoCorr <> "" Then
            MsgBox "TipoMovimentoCorr Não Cadastrado", vbExclamation, "Atenção"
            TxtTipoMovimentoCorr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub

Private Sub TxtDebiteDepr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDebiteDepr.SelStart = 0
    TxtDebiteDepr.SelLength = Len(TxtDebiteDepr)
    TxtDebiteDepr.BackColor = &H80000016
End Sub
Private Sub TxtDebiteDepr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDebiteDepr = ""
        FocoPoint = True
        Set Foco = Me.TxtDebiteDepr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDebiteDepr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDebiteDepr_LostFocus()
    TxtDebiteDepr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDebiteDepr) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDebiteDepr: Mascara: TxtDebiteDepr = MascRet
        DescricaoDebiteDepr
    End If
End Sub
Private Sub DescricaoDebiteDepr()
    If TxtDebiteDepr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtDebiteDepr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblDebiteDeprDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
        If TblCons("Elementar") <> "E" Then
            MsgBox "DebiteDepr Não é Elementar", vbExclamation, "Atenção"
            TxtDebiteDepr = ""
            TxtDebiteDepr.SetFocus
            Exit Sub
        End If
    Else
        LblDebiteDeprDescricao.Caption = ""
        If TxtDebiteDepr <> "" Then
            MsgBox "DebiteDepr Não Cadastrado", vbExclamation, "Atenção"
            TxtDebiteDepr = ""
            TxtDebiteDepr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCrediteDepr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCrediteDepr.SelStart = 0
    TxtCrediteDepr.SelLength = Len(TxtCrediteDepr)
    TxtCrediteDepr.BackColor = &H80000016
End Sub
Private Sub TxtCrediteDepr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCrediteDepr = ""
        FocoPoint = True
        Set Foco = Me.TxtCrediteDepr
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrediteDepr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrediteDepr_LostFocus()
    TxtCrediteDepr.BackColor = &H80000005
    If TxtDebiteDepr = "" Or TxtCrediteDepr = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtCrediteDepr) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtCrediteDepr: Mascara: TxtCrediteDepr = MascRet
        DescricaoCrediteDepr
    End If
    If TxtDebiteDepr = TxtCrediteDepr And TxtDebiteDepr <> "00000-0" Then
        MsgBox "Não pode ser a mesma Conta", vbExclamation, "Atenção"
        TxtDebiteDepr.SetFocus
    End If
End Sub
Private Sub DescricaoCrediteDepr()
    If TxtCrediteDepr = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtCrediteDepr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCrediteDeprDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
        If TblCons("Elementar") <> "E" Then
            MsgBox "CrediteDepr Não é Elementar", vbExclamation, "Atenção"
            TxtCrediteDepr = ""
            TxtCrediteDepr.SetFocus
            Exit Sub
        End If
    Else
        LblCrediteDeprDescricao.Caption = ""
        If TxtCrediteDepr <> "" Then
            MsgBox "CrediteDepr Não Cadastrado", vbExclamation, "Atenção"
            TxtCrediteDepr = ""
            TxtCrediteDepr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoMovimentoDepr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimentoDepr.SelStart = 0
    TxtTipoMovimentoDepr.SelLength = Len(TxtTipoMovimentoDepr)
    TxtTipoMovimentoDepr.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimentoDepr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimentoDepr = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimentoDepr
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimentoDepr_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTipoMovimentoDepr_LostFocus()
    TxtTipoMovimentoDepr.BackColor = &H80000005
    If TxtTipoMovimentoDepr = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtTipoMovimentoDepr) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimentoDepr: Mascara: TxtTipoMovimentoDepr = MascRet
        DescricaoTipoMovimentoDepr
    End If
End Sub
Private Sub DescricaoTipoMovimentoDepr()
    If TxtTipoMovimentoDepr = "" Then Exit Sub
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimentoDepr)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Ms = TblCons("Nome")
        CtaDeb = ""
        CtaCre = ""
        If TxtTipoMovimentoDepr <> "000" Then
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Debite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaDeb = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           SQL = " SELECT Descricao FROM ContPlano WHERE Empresa = '01' AND Redutor = " + AspTip + Right(TblCons("Credite"), 7) + AspTip
           Set TblConsCta = AbreTabela.SqlSELECT(SQL)
           If Not (TblConsCta.EOF) Then
              CtaCre = TblConsCta("Descricao")
           End If
           Set TblConsCta = Nothing
           Ms = Ms + vbCrLf + Right(TblCons("Debite"), 7) + " " + TblCons("Debite") + " " + CtaDeb + vbCrLf + Right(TblCons("Credite"), 7) + " " + TblCons("Credite") + " " + CtaCre
        End If
        LblTipoMovimentoDeprDescricao.Caption = Ms
    Else
        LblTipoMovimentoDeprDescricao.Caption = ""
        If TxtTipoMovimentoDepr <> "" Then
            MsgBox "TipoMovimentoDepr Não Cadastrado", vbExclamation, "Atenção"
            TxtTipoMovimentoDepr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
