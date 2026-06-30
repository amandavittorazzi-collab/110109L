VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivSpedPisCofinsApur 
   Caption         =   "Cadastro de Apuração de Bases"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11490
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivSpedPisCofinsApur.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11490
   Begin VB.Frame FrmPrincipal 
      Height          =   5925
      Left            =   90
      TabIndex        =   0
      Top             =   420
      Width           =   11415
      Begin VB.TextBox TxtOrigem 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7150
         MaxLength       =   10
         TabIndex        =   32
         Top             =   2670
         Width           =   800
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   14
         TabIndex        =   2
         Top             =   690
         Width           =   1500
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3960
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   4
         Top             =   690
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9450
         MaxLength       =   10
         TabIndex        =   7
         Top             =   690
         Width           =   1200
      End
      Begin VB.TextBox TxtCstPis 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   2
         TabIndex        =   9
         Top             =   1020
         Width           =   420
      End
      Begin VB.TextBox TxtAliqPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1400
         MaxLength       =   9
         TabIndex        =   12
         Top             =   1350
         Width           =   1080
      End
      Begin VB.TextBox TxtBasePis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4500
         MaxLength       =   16
         TabIndex        =   14
         Top             =   1350
         Width           =   1920
      End
      Begin VB.TextBox TxtPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8760
         MaxLength       =   16
         TabIndex        =   16
         Top             =   1350
         Width           =   1920
      End
      Begin VB.TextBox TxtCstCofins 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   2
         TabIndex        =   18
         Top             =   1680
         Width           =   420
      End
      Begin VB.TextBox TxtAliqCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1400
         MaxLength       =   9
         TabIndex        =   21
         Top             =   2010
         Width           =   1080
      End
      Begin VB.TextBox TxtCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8730
         MaxLength       =   16
         TabIndex        =   25
         Top             =   2010
         Width           =   1920
      End
      Begin VB.TextBox TxtBaseCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4500
         MaxLength       =   16
         TabIndex        =   23
         Top             =   2010
         Width           =   1920
      End
      Begin VB.TextBox TxtBaseCred 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   2
         TabIndex        =   27
         Top             =   2340
         Width           =   420
      End
      Begin VB.TextBox TxtRegFiscal 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   10
         TabIndex        =   30
         Top             =   2670
         Width           =   1200
      End
      Begin VB.TextBox TxtNatRec 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   3
         TabIndex        =   34
         Top             =   3000
         Width           =   580
      End
      Begin VB.TextBox TxtValorTrib 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1400
         MaxLength       =   16
         TabIndex        =   36
         Top             =   3330
         Width           =   1920
      End
      Begin VB.TextBox TxtValorNaoTrib 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6015
         MaxLength       =   16
         TabIndex        =   38
         Top             =   3330
         Width           =   1920
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   39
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
         TabIndex        =   40
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsApur.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   41
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsApur.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   42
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
         TabIndex        =   43
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsApur.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   44
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsApur.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   45
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivSpedPisCofinsApur.frx":2052
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   46
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   47
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10560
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
         Left            =   -30
         Top             =   5370
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   10
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":46FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsApur.frx":4A16
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   49
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivSpedPisCofinsApur.frx":4D32
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Origem :"
         Height          =   210
         Left            =   6500
         TabIndex        =   31
         Top             =   2670
         Width           =   600
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   300
         TabIndex        =   1
         Top             =   690
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   3100
         TabIndex        =   3
         Top             =   690
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4425
         TabIndex        =   5
         Top             =   690
         Width           =   3345
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   8100
         TabIndex        =   6
         Top             =   690
         Width           =   420
      End
      Begin VB.Label LblCstPis 
         AutoSize        =   -1  'True
         Caption         =   "&Cst Pis :"
         Height          =   210
         Left            =   300
         TabIndex        =   8
         Top             =   1020
         Width           =   585
      End
      Begin VB.Label LblCstPisDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1875
         TabIndex        =   10
         Top             =   1020
         Width           =   5895
      End
      Begin VB.Label LblAliqPis 
         AutoSize        =   -1  'True
         Caption         =   "&Aliq Pis :"
         Height          =   210
         Left            =   300
         TabIndex        =   11
         Top             =   1350
         Width           =   615
      End
      Begin VB.Label LblBasePis 
         AutoSize        =   -1  'True
         Caption         =   "&Base Pis :"
         Height          =   210
         Left            =   3600
         TabIndex        =   13
         Top             =   1350
         Width           =   720
      End
      Begin VB.Label LblPis 
         AutoSize        =   -1  'True
         Caption         =   "&Pis :"
         Height          =   210
         Left            =   8100
         TabIndex        =   15
         Top             =   1350
         Width           =   300
      End
      Begin VB.Label LblCstCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Cst Cofins :"
         Height          =   210
         Left            =   300
         TabIndex        =   17
         Top             =   1680
         Width           =   840
      End
      Begin VB.Label LblCstCofinsDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1875
         TabIndex        =   19
         Top             =   1680
         Width           =   5895
      End
      Begin VB.Label LblAliqCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Aliq Cofins :"
         Height          =   210
         Left            =   300
         TabIndex        =   20
         Top             =   2010
         Width           =   870
      End
      Begin VB.Label LblCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Cofins :"
         Height          =   210
         Left            =   8100
         TabIndex        =   24
         Top             =   2010
         Width           =   555
      End
      Begin VB.Label LblBaseCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Base Cofins :"
         Height          =   210
         Left            =   3600
         TabIndex        =   22
         Top             =   2010
         Width           =   975
      End
      Begin VB.Label LblBaseCred 
         AutoSize        =   -1  'True
         Caption         =   "&Base Cred :"
         Height          =   210
         Left            =   300
         TabIndex        =   26
         Top             =   2340
         Width           =   855
      End
      Begin VB.Label LblBaseCredDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1875
         TabIndex        =   28
         Top             =   2340
         Width           =   5895
      End
      Begin VB.Label LblRegFiscal 
         AutoSize        =   -1  'True
         Caption         =   "&Reg Fiscal :"
         Height          =   210
         Left            =   300
         TabIndex        =   29
         Top             =   2670
         Width           =   840
      End
      Begin VB.Label LblNatRec 
         AutoSize        =   -1  'True
         Caption         =   "&Nat Rec :"
         Height          =   210
         Left            =   300
         TabIndex        =   33
         Top             =   3000
         Width           =   660
      End
      Begin VB.Label LblValorTrib 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Trib :"
         Height          =   210
         Left            =   300
         TabIndex        =   35
         Top             =   3330
         Width           =   795
      End
      Begin VB.Label LblValorNaoTrib 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Nao Trib :"
         Height          =   210
         Left            =   4845
         TabIndex        =   37
         Top             =   3330
         Width           =   1125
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
         TabIndex        =   50
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   48
      Top             =   0
      Width           =   11490
      _ExtentX        =   20267
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   12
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
            Object.Visible         =   0   'False
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importar"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivSpedPisCofinsApur"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofinsApur As Recordset
Dim TblLivSpedPisCofinsApurAux As Recordset
Dim Registro As String

Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    AnalisaLivSpedPisCofinsApur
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
    TlbOpcoes.Buttons(8).Enabled = True
    TlbOpcoes.Buttons(10).Enabled = True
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
    TlbOpcoes.Buttons(8).Enabled = False
    TlbOpcoes.Buttons(10).Enabled = False
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRegistro.Enabled = True
    TxtEmpresa.Enabled = True
    TxtData.Enabled = True
    TxtCstPis.Enabled = True
    TxtAliqPis.Enabled = True
    TxtBasePis.Enabled = True
    TxtPis.Enabled = True
    TxtCstCofins.Enabled = True
    TxtAliqCofins.Enabled = True
    TxtCofins.Enabled = True
    TxtBaseCofins.Enabled = True
    TxtBaseCred.Enabled = True
    TxtRegFiscal.Enabled = True
    TxtOrigem.Enabled = True
    TxtNatRec.Enabled = True
    TxtValorTrib.Enabled = True
    TxtValorNaoTrib.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtCstPis.Enabled = False
    TxtAliqPis.Enabled = False
    TxtBasePis.Enabled = False
    TxtPis.Enabled = False
    TxtCstCofins.Enabled = False
    TxtAliqCofins.Enabled = False
    TxtCofins.Enabled = False
    TxtBaseCofins.Enabled = False
    TxtBaseCred.Enabled = False
    TxtRegFiscal.Enabled = False
    TxtOrigem.Enabled = False
    TxtNatRec.Enabled = False
    TxtValorTrib.Enabled = False
    TxtValorNaoTrib.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofinsApur.EOF Or TblLivSpedPisCofinsApur.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM " + TabLivSpedPisCofinsApur + " WHERE Registro = " + MSqlStr(TblLivSpedPisCofinsApur("Registro"))
    Set TblLivSpedPisCofinsApurAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofinsApurAux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofinsApurAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofinsApurAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("Data"))) Then TxtData = Trim(TblLivSpedPisCofinsApurAux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("CstPis"))) Then TxtCstPis = Trim(TblLivSpedPisCofinsApurAux("CstPis")) Else TxtCstPis = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("AliqPis"))) Then TxtAliqPis = MFormat(TblLivSpedPisCofinsApurAux("AliqPis"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsApurAux("BasePis"))) Then TxtBasePis = MFormat(TblLivSpedPisCofinsApurAux("BasePis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsApurAux("Pis"))) Then TxtPis = MFormat(TblLivSpedPisCofinsApurAux("Pis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsApurAux("CstCofins"))) Then TxtCstCofins = Trim(TblLivSpedPisCofinsApurAux("CstCofins")) Else TxtCstCofins = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("AliqCofins"))) Then TxtAliqCofins = MFormat(TblLivSpedPisCofinsApurAux("AliqCofins"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsApurAux("Cofins"))) Then TxtCofins = MFormat(TblLivSpedPisCofinsApurAux("Cofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsApurAux("BaseCofins"))) Then TxtBaseCofins = MFormat(TblLivSpedPisCofinsApurAux("BaseCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsApurAux("BaseCred"))) Then TxtBaseCred = Trim(TblLivSpedPisCofinsApurAux("BaseCred")) Else TxtBaseCred = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("RegFiscal"))) Then TxtRegFiscal = Trim(TblLivSpedPisCofinsApurAux("RegFiscal")) Else TxtRegFiscal = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("Origem"))) Then TxtOrigem = Trim(TblLivSpedPisCofinsApurAux("Origem")) Else TxtOrigem = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("NatRec"))) Then TxtNatRec = Trim(TblLivSpedPisCofinsApurAux("NatRec")) Else TxtNatRec = ""
    If Not (IsNull(TblLivSpedPisCofinsApurAux("ValorTrib"))) Then TxtValorTrib = MFormat(TblLivSpedPisCofinsApurAux("ValorTrib"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsApurAux("ValorNaoTrib"))) Then TxtValorNaoTrib = MFormat(TblLivSpedPisCofinsApurAux("ValorNaoTrib"), "999999999999#,##")
    DescricaoEmpresa
    DescricaoCstPis
    DescricaoCstCofins
    DescricaoBaseCred
    Registro = TxtRegistro
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtData
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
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
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##############"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstPis": CpoTxt(NCpo) = TxtCstPis: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqPis": CpoTxt(NCpo) = TxtAliqPis: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = TxtBasePis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pis": CpoTxt(NCpo) = TxtPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstCofins": CpoTxt(NCpo) = TxtCstCofins: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqCofins": CpoTxt(NCpo) = TxtAliqCofins: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cofins": CpoTxt(NCpo) = TxtCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = TxtBaseCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseCred": CpoTxt(NCpo) = TxtBaseCred: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = TxtRegFiscal: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Origem": CpoTxt(NCpo) = TxtOrigem: CpoMas(NCpo) = "A4"
    NCpo = NCpo + 1: Cpo(NCpo) = "NatRec": CpoTxt(NCpo) = TxtNatRec: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTrib": CpoTxt(NCpo) = TxtValorTrib: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorNaoTrib": CpoTxt(NCpo) = TxtValorNaoTrib: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Total": CpoTxt(NCpo) = MVal(TxtValorNaoTrib) + MVal(TxtValorTrib): CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE " + TabLivSpedPisCofinsApur + " WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO " + TabLivSpedPisCofinsApur + "(" + Chr(13)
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
        SQL = "UPDATE " + TabLivSpedPisCofinsApur + " SET " + Chr(13)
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
    If TxtRegistro = "" Then Exit Sub
    FocoPoint = False
    TxtRegistro = ""
    TxtEmpresa = ""
    TxtData = ""
    TxtCstPis = ""
    TxtAliqPis = ""
    TxtBasePis = ""
    TxtPis = ""
    TxtCstCofins = ""
    TxtAliqCofins = ""
    TxtCofins = ""
    TxtBaseCofins = ""
    TxtBaseCred = ""
    TxtRegFiscal = ""
    TxtOrigem = ""
    TxtNatRec = ""
    TxtValorTrib = ""
    TxtValorNaoTrib = ""
    LblEmpresaDescricao.Caption = ""
    LblCstPisDescricao.Caption = ""
    LblCstCofinsDescricao.Caption = ""
    LblBaseCredDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        'If TxtRegistro  = "" Then TxtRegistro.SetFocus : Exit Sub
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtData  = "" Then TxtData.SetFocus : Exit Sub
        'If TxtCstPis  = "" Then TxtCstPis.SetFocus : Exit Sub
        'If TxtAliqPis  = "" Then TxtAliqPis.SetFocus : Exit Sub
        'If TxtBasePis  = "" Then TxtBasePis.SetFocus : Exit Sub
        'If TxtPis  = "" Then TxtPis.SetFocus : Exit Sub
        'If TxtCstCofins  = "" Then TxtCstCofins.SetFocus : Exit Sub
        'If TxtAliqCofins  = "" Then TxtAliqCofins.SetFocus : Exit Sub
        'If TxtCofins  = "" Then TxtCofins.SetFocus : Exit Sub
        'If TxtBaseCofins  = "" Then TxtBaseCofins.SetFocus : Exit Sub
        'If TxtBaseCred  = "" Then TxtBaseCred.SetFocus : Exit Sub
        'If TxtRegFiscal  = "" Then TxtRegFiscal.SetFocus : Exit Sub
        'If TxtOrigem  = "" Then TxtOrigem.SetFocus : Exit Sub
        'If TxtNatRec  = "" Then TxtNatRec.SetFocus : Exit Sub
        'If TxtValorTrib  = "" Then TxtValorTrib.SetFocus : Exit Sub
        'If TxtValorNaoTrib  = "" Then TxtValorNaoTrib.SetFocus : Exit Sub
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
        '************************************************************************************************************************
        CmdOkEfetivar.Visible = True
        '************************************************************************************************************************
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
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofinsApur.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofinsApur"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivSpedPisCofinsApur.Show
    End If
    If Button.Key = "CmdImportar" Then
        Unload Me
        FrmLivSpedPisCofins.Show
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
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CadLivSpedPisCofinsApur WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofinsApur = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsApur.EOF) Then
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
    If Not (TblLivSpedPisCofinsApur.EOF) Then
        TblLivSpedPisCofinsApur.MoveFirst
        Ler_Tabela
        Navega.Value = 0
    End If
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    If TblLivSpedPisCofinsApur.BOF Then Exit Sub
    TblLivSpedPisCofinsApur.MovePrevious
    If TblLivSpedPisCofinsApur.BOF Then Exit Sub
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
    If TblLivSpedPisCofinsApur.EOF Then Exit Sub
    TblLivSpedPisCofinsApur.MoveNext
    If TblLivSpedPisCofinsApur.EOF Then Exit Sub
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
    TblLivSpedPisCofinsApur.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofinsApur.AbsolutePosition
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
    TblLivSpedPisCofinsApur.MoveFirst
    TblLivSpedPisCofinsApur.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM " + TabLivSpedPisCofinsApur + ""
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM " + TabLivSpedPisCofinsApur + ""
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofinsApur = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsApur.MoveFirst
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
    SQL = "SELECT Count(*) FROM " + TabLivSpedPisCofinsApur + ""
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM " + TabLivSpedPisCofinsApur + ""
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofinsApur = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsApur.MoveFirst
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
        If TxtCodigo = "" Then
            TxtRegistro = TblWorkEmp("Empresa") + PSqlRegTimer(12)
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
        FrmGridLivSpedPisCofinsApur.Show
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
    TxtRegistro = MFormat(TxtRegistro, "##############")
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DispLblNavegacao
    SQL = "SELECT Registro FROM " + TabLivSpedPisCofinsApur + " WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofinsApur = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofinsApur.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção !!!"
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção !!!"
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
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtEmpresa = ""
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
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        TxtData = MFormat(TxtData, "##/##/####")
    End If
End Sub
Private Sub TxtCstPis_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCstPis.SelStart = 0
    TxtCstPis.SelLength = Len(TxtCstPis)
    TxtCstPis.BackColor = &H80000016
End Sub
Private Sub TxtCstPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCstPis = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCstPis
        FrmGridLivSTributariaPisCofins.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCstPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCstPis_LostFocus()
    TxtCstPis.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCstPis) <> 0 Then
        TxtCstPis = MFormat(TxtCstPis, "##")
        DescricaoCstPis
    End If
End Sub
Private Sub DescricaoCstPis()
    If TxtCstPis = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstPis)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstPisDescricao.Caption = TblCons("Descricao")
    Else
        LblCstPisDescricao.Caption = ""
        If TxtCstPis <> "" Then
            MsgBox "CstPis Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCstPis = ""
            TxtCstPis.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAliqPis_GotFocus()
    TxtAliqPis.SelStart = 0
    TxtAliqPis.SelLength = Len(TxtAliqPis)
    TxtAliqPis.BackColor = &H80000016
End Sub
Private Sub TxtAliqPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliqPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAliqPis_LostFocus()
    TxtAliqPis.BackColor = &H80000005
    If Len(TxtAliqPis) <> 0 Then
        TxtAliqPis = MFormat(TxtAliqPis, "999#,####")
    End If
End Sub
Private Sub TxtBasePis_GotFocus()
    TxtBasePis.SelStart = 0
    TxtBasePis.SelLength = Len(TxtBasePis)
    TxtBasePis.BackColor = &H80000016
End Sub
Private Sub TxtBasePis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBasePis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBasePis_LostFocus()
    TxtBasePis.BackColor = &H80000005
    If Len(TxtBasePis) <> 0 Then
        TxtBasePis = MFormat(TxtBasePis, "999999999999#,##")
    End If
End Sub
Private Sub TxtPis_GotFocus()
    If TxtRegistro <> "" And TxtPis = "" Then
        TxtPis = MFormat(MVal(TxtBasePis) * MVal(TxtAliqPis) / 100, "999999999999#,##")
    End If
    TxtPis.SelStart = 0
    TxtPis.SelLength = Len(TxtPis)
    TxtPis.BackColor = &H80000016
End Sub
Private Sub TxtPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtPis_LostFocus()
    TxtPis.BackColor = &H80000005
    If Len(TxtPis) <> 0 Then
        TxtPis = MFormat(TxtPis, "999999999999#,##")
    End If
End Sub
Private Sub TxtCstCofins_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCstCofins.SelStart = 0
    TxtCstCofins.SelLength = Len(TxtCstCofins)
    TxtCstCofins.BackColor = &H80000016
End Sub
Private Sub TxtCstCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCstCofins = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCstCofins
        FrmGridLivSTributariaPisCofins.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCstCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCstCofins_LostFocus()
    TxtCstCofins.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCstCofins) <> 0 Then
        TxtCstCofins = MFormat(TxtCstCofins, "##")
        DescricaoCstCofins
    End If
End Sub
Private Sub DescricaoCstCofins()
    If TxtCstCofins = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstCofins)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstCofinsDescricao.Caption = TblCons("Descricao")
    Else
        LblCstCofinsDescricao.Caption = ""
        If TxtCstCofins <> "" Then
            MsgBox "CstCofins Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCstCofins = ""
            TxtCstCofins.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtAliqCofins_GotFocus()
    TxtAliqCofins.SelStart = 0
    TxtAliqCofins.SelLength = Len(TxtAliqCofins)
    TxtAliqCofins.BackColor = &H80000016
End Sub
Private Sub TxtAliqCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliqCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAliqCofins_LostFocus()
    TxtAliqCofins.BackColor = &H80000005
    If Len(TxtAliqCofins) <> 0 Then
        TxtAliqCofins = MFormat(TxtAliqCofins, "999#,####")
    End If
End Sub
Private Sub TxtCofins_GotFocus()
    If TxtRegistro <> "" And TxtCofins = "" Then
        TxtCofins = MFormat(MVal(TxtBaseCofins) * MVal(TxtAliqCofins) / 100, "999999999999#,##")
    End If
    TxtCofins.SelStart = 0
    TxtCofins.SelLength = Len(TxtCofins)
    TxtCofins.BackColor = &H80000016
End Sub
Private Sub TxtCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCofins_LostFocus()
    TxtCofins.BackColor = &H80000005
    If Len(TxtCofins) <> 0 Then
        TxtCofins = MFormat(TxtCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtBaseCofins_GotFocus()
    TxtBaseCofins.SelStart = 0
    TxtBaseCofins.SelLength = Len(TxtBaseCofins)
    TxtBaseCofins.BackColor = &H80000016
End Sub
Private Sub TxtBaseCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBaseCofins_LostFocus()
    TxtBaseCofins.BackColor = &H80000005
    If Len(TxtBaseCofins) <> 0 Then
        TxtBaseCofins = MFormat(TxtBaseCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtBaseCred_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBaseCred.SelStart = 0
    TxtBaseCred.SelLength = Len(TxtBaseCred)
    TxtBaseCred.BackColor = &H80000016
End Sub
Private Sub TxtBaseCred_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBaseCred = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtBaseCred
        FrmGridLivsPedPisCofinsBaseCalc.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseCred_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBaseCred_LostFocus()
    TxtBaseCred.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBaseCred) <> 0 Then
        TxtBaseCred = MFormat(TxtBaseCred, "##")
        DescricaoBaseCred
    End If
End Sub
Private Sub DescricaoBaseCred()
    If TxtBaseCred = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivsPedPisCofinsBaseCalc WHERE Codigo = " + MSqlStr(TxtBaseCred)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblBaseCredDescricao.Caption = TblCons("Nome")
    Else
        LblBaseCredDescricao.Caption = ""
        If TxtBaseCred <> "" Then
            MsgBox "BaseCred Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtBaseCred = ""
            TxtBaseCred.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtRegFiscal_GotFocus()
    TxtRegFiscal.SelStart = 0
    TxtRegFiscal.SelLength = Len(TxtRegFiscal)
    TxtRegFiscal.BackColor = &H80000016
End Sub
Private Sub TxtRegFiscal_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
'        TxtRegFiscal = ""
'        FocoPoint = True
'        FGrid = True
'        Set Foco = Me.TxtRegFiscal
'        FrmGridRegFiscal.Show
'    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegFiscal_KeyPress(KeyAscii As Integer)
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
End Sub
Private Sub TxtRegFiscal_LostFocus()
    TxtRegFiscal.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtOrigem_GotFocus()
    TxtOrigem.SelStart = 0
    TxtOrigem.SelLength = Len(TxtOrigem)
    TxtOrigem.BackColor = &H80000016
End Sub
Private Sub TxtOrigem_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
'        TxtOrigem = ""
'        FocoPoint = True
'        FGrid = True
'        Set Foco = Me.TxtOrigem
'        FrmGridOrigem.Show
'    End If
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
End Sub
Private Sub TxtOrigem_LostFocus()
    TxtOrigem.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtNatRec_GotFocus()
    TxtNatRec.SelStart = 0
    TxtNatRec.SelLength = Len(TxtNatRec)
    TxtNatRec.BackColor = &H80000016
End Sub
Private Sub TxtNatRec_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNatRec_KeyPress(KeyAscii As Integer)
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
Private Sub TxtNatRec_LostFocus()
    TxtNatRec.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtNatRec) <> 0 Then
        TxtNatRec = MFormat(TxtNatRec, "###")
    End If
End Sub
Private Sub TxtValorTrib_GotFocus()
    TxtValorTrib.SelStart = 0
    TxtValorTrib.SelLength = Len(TxtValorTrib)
    TxtValorTrib.BackColor = &H80000016
End Sub
Private Sub TxtValorTrib_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorTrib_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValorTrib_LostFocus()
    TxtValorTrib.BackColor = &H80000005
    If Len(TxtValorTrib) <> 0 Then
        TxtValorTrib = MFormat(TxtValorTrib, "999999999999#,##")
    End If
End Sub
Private Sub TxtValorNaoTrib_GotFocus()
    TxtValorNaoTrib.SelStart = 0
    TxtValorNaoTrib.SelLength = Len(TxtValorNaoTrib)
    TxtValorNaoTrib.BackColor = &H80000016
End Sub
Private Sub TxtValorNaoTrib_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorNaoTrib_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValorNaoTrib_LostFocus()
    TxtValorNaoTrib.BackColor = &H80000005
    If Len(TxtValorNaoTrib) <> 0 Then
        TxtValorNaoTrib = MFormat(TxtValorNaoTrib, "999999999999#,##")
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
