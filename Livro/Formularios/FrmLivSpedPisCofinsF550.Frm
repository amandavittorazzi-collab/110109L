VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivSpedPisCofinsF550 
   Caption         =   "Consolidação das Operações com Base no Lucro Presumido"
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
   Icon            =   "FrmLivSpedPisCofinsF550.frx":0000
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
      Top             =   390
      Width           =   11355
      Begin VB.TextBox TxtContaDescricao 
         Height          =   315
         Left            =   3660
         MaxLength       =   50
         TabIndex        =   32
         Tag             =   "2"
         Top             =   3350
         Width           =   7545
      End
      Begin VB.TextBox TxtContaContabil 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   20
         TabIndex        =   31
         Tag             =   "2"
         Top             =   3350
         Width           =   2280
      End
      Begin VB.TextBox TxtCodMod 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   2
         TabIndex        =   24
         Top             =   2650
         Width           =   420
      End
      Begin VB.TextBox TxtCfop 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4300
         MaxLength       =   4
         TabIndex        =   26
         Top             =   2650
         Width           =   480
      End
      Begin VB.TextBox TxtConta 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   19
         TabIndex        =   28
         Top             =   3000
         Width           =   2280
      End
      Begin VB.TextBox TxtVlCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9300
         Locked          =   -1  'True
         MaxLength       =   16
         TabIndex        =   55
         Top             =   2300
         Width           =   1920
      End
      Begin VB.TextBox TxtAliqCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7300
         MaxLength       =   9
         TabIndex        =   22
         Top             =   2300
         Width           =   1080
      End
      Begin VB.TextBox TxtVlBcCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4300
         MaxLength       =   16
         TabIndex        =   20
         Top             =   2300
         Width           =   1920
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   10
         TabIndex        =   2
         Top             =   550
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3480
         MaxLength       =   2
         TabIndex        =   48
         Top             =   550
         Width           =   420
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9900
         MaxLength       =   10
         TabIndex        =   51
         Top             =   550
         Width           =   1250
      End
      Begin VB.TextBox TxtVlRecComp 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   4
         ToolTipText     =   "Valor Total da Receita Auferida"
         Top             =   900
         Width           =   1920
      End
      Begin VB.TextBox TxtCstPis 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   2
         TabIndex        =   6
         Top             =   1250
         Width           =   420
      End
      Begin VB.TextBox TxtVlDescPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   9
         Top             =   1600
         Width           =   1920
      End
      Begin VB.TextBox TxtVlBcPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4300
         MaxLength       =   16
         TabIndex        =   11
         Top             =   1600
         Width           =   1920
      End
      Begin VB.TextBox TxtAliqPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7300
         MaxLength       =   9
         TabIndex        =   13
         Top             =   1600
         Width           =   1080
      End
      Begin VB.TextBox TxtVlPis 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9300
         Locked          =   -1  'True
         MaxLength       =   16
         TabIndex        =   53
         Top             =   1600
         Width           =   1920
      End
      Begin VB.TextBox TxtCstCofins 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         MaxLength       =   2
         TabIndex        =   15
         Top             =   1950
         Width           =   420
      End
      Begin VB.TextBox TxtVlDescCofins 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1350
         MaxLength       =   16
         TabIndex        =   18
         Top             =   2300
         Width           =   1920
      End
      Begin VB.TextBox TxtInfoCompl 
         Height          =   315
         Left            =   1350
         MaxLength       =   100
         TabIndex        =   34
         Top             =   3700
         Width           =   9850
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   35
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
         TabIndex        =   36
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF550.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   37
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF550.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   38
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
         TabIndex        =   39
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF550.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   40
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivSpedPisCofinsF550.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   41
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivSpedPisCofinsF550.frx":2052
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   42
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   43
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   0
         Top             =   5460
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
         Left            =   10770
         Top             =   5460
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
               Picture         =   "FrmLivSpedPisCofinsF550.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":46FC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivSpedPisCofinsF550.frx":4A16
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   45
         ToolTipText     =   "Efetivar"
         Top             =   4550
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivSpedPisCofinsF550.frx":4D30
      End
      Begin VB.Label LblContaContabil 
         AutoSize        =   -1  'True
         Caption         =   "&Conta Contábil :"
         Height          =   210
         Left            =   150
         TabIndex        =   30
         Top             =   3350
         Width           =   1125
      End
      Begin VB.Label LblContaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   3660
         TabIndex        =   29
         Top             =   3000
         Width           =   7545
      End
      Begin VB.Label LblCodMod 
         AutoSize        =   -1  'True
         Caption         =   "&Cod Mod :"
         Height          =   210
         Left            =   150
         TabIndex        =   23
         Top             =   2655
         Width           =   720
      End
      Begin VB.Label LblCfop 
         AutoSize        =   -1  'True
         Caption         =   "&Cfop :"
         Height          =   210
         Left            =   3350
         TabIndex        =   25
         Top             =   2650
         Width           =   435
      End
      Begin VB.Label LblConta 
         AutoSize        =   -1  'True
         Caption         =   "&Cta.Referêncial :"
         Height          =   210
         Left            =   150
         TabIndex        =   27
         Top             =   3000
         Width           =   1200
      End
      Begin VB.Label LblVlCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Vl Cofins :"
         Height          =   210
         Left            =   8550
         TabIndex        =   54
         Top             =   2295
         Width           =   750
      End
      Begin VB.Label LblAliqCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Aliq Cofins :"
         Height          =   210
         Left            =   6450
         TabIndex        =   21
         Top             =   2295
         Width           =   870
      End
      Begin VB.Label LblVlBcCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Vl Bc Cofins:"
         Height          =   210
         Left            =   3345
         TabIndex        =   19
         Top             =   2295
         Width           =   945
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   550
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   2730
         TabIndex        =   47
         Top             =   550
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   3900
         TabIndex        =   49
         Top             =   550
         Width           =   5205
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   9360
         TabIndex        =   50
         Top             =   550
         Width           =   420
      End
      Begin VB.Label LblVlRecComp 
         AutoSize        =   -1  'True
         Caption         =   "&Vl Rec Comp :"
         Height          =   210
         Left            =   150
         TabIndex        =   3
         Top             =   900
         Width           =   1020
      End
      Begin VB.Label LblCstPis 
         AutoSize        =   -1  'True
         Caption         =   "&Cst Pis :"
         Height          =   210
         Left            =   150
         TabIndex        =   5
         Top             =   1245
         Width           =   585
      End
      Begin VB.Label LblCstPisDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1800
         TabIndex        =   7
         Top             =   1250
         Width           =   5895
      End
      Begin VB.Label LblVlDescPis 
         AutoSize        =   -1  'True
         Caption         =   "&Vl Desc Pis :"
         Height          =   210
         Left            =   150
         TabIndex        =   8
         Top             =   1605
         Width           =   915
      End
      Begin VB.Label LblVlBcPis 
         AutoSize        =   -1  'True
         Caption         =   "&Vl Bc Pis :"
         Height          =   210
         Left            =   3350
         TabIndex        =   10
         Top             =   1605
         Width           =   735
      End
      Begin VB.Label LblAliqPis 
         AutoSize        =   -1  'True
         Caption         =   "&Aliq Pis :"
         Height          =   210
         Left            =   6450
         TabIndex        =   12
         Top             =   1605
         Width           =   615
      End
      Begin VB.Label LblVlPis 
         AutoSize        =   -1  'True
         Caption         =   "&Vl Pis :"
         Height          =   210
         Left            =   8550
         TabIndex        =   52
         Top             =   1605
         Width           =   495
      End
      Begin VB.Label LblCstCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Cst Cofins :"
         Height          =   210
         Left            =   150
         TabIndex        =   14
         Top             =   1950
         Width           =   840
      End
      Begin VB.Label LblCstCofinsDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1800
         TabIndex        =   16
         Top             =   1950
         Width           =   5895
      End
      Begin VB.Label LblVlDescCofins 
         AutoSize        =   -1  'True
         Caption         =   "&Vl Desc Cofins :"
         Height          =   210
         Left            =   150
         TabIndex        =   17
         Top             =   2295
         Width           =   1170
      End
      Begin VB.Label LblInfoCompl 
         AutoSize        =   -1  'True
         Caption         =   "&Info Compl :"
         Height          =   210
         Left            =   150
         TabIndex        =   33
         Top             =   3700
         Width           =   840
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
         TabIndex        =   46
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   44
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
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdImportar"
            Object.ToolTipText     =   "Importação"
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
Attribute VB_Name = "FrmLivSpedPisCofinsF550"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblLivSpedPisCofinsF550 As Recordset
Dim TblLivSpedPisCofinsF550Aux As Recordset
Dim Registro As String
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
    '****************************************************************************************************************************
    '                    HELP
    '****************************************************************************************************************************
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
    TxtVlRecComp.Enabled = True
    TxtCstPis.Enabled = True
    TxtVlDescPis.Enabled = True
    TxtVlBcPis.Enabled = True
    TxtAliqPis.Enabled = True
    TxtVlPis.Enabled = True
    TxtCstCofins.Enabled = True
    TxtVlDescCofins.Enabled = True
    TxtVlBcCofins.Enabled = True
    TxtAliqCofins.Enabled = True
    TxtVlCofins.Enabled = True
    TxtCodMod.Enabled = True
    TxtCfop.Enabled = True
    TxtConta.Enabled = True
    TxtContaContabil.Enabled = True
    TxtContaDescricao.Enabled = True
    TxtInfoCompl.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtVlRecComp.Enabled = False
    TxtCstPis.Enabled = False
    TxtVlDescPis.Enabled = False
    TxtVlBcPis.Enabled = False
    TxtAliqPis.Enabled = False
    TxtVlPis.Enabled = False
    TxtCstCofins.Enabled = False
    TxtVlDescCofins.Enabled = False
    TxtVlBcCofins.Enabled = False
    TxtAliqCofins.Enabled = False
    TxtVlCofins.Enabled = False
    TxtCodMod.Enabled = False
    TxtCfop.Enabled = False
    TxtConta.Enabled = False
    TxtContaContabil.Enabled = False
    TxtContaDescricao.Enabled = False
    TxtInfoCompl.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivSpedPisCofinsF550.EOF Or TblLivSpedPisCofinsF550.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivSpedPisCofinsF550 WHERE Registro = " + MSqlStr(TblLivSpedPisCofinsF550("Registro"))
    Set TblLivSpedPisCofinsF550Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("Registro"))) Then TxtRegistro = Trim(TblLivSpedPisCofinsF550Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("Empresa"))) Then TxtEmpresa = Trim(TblLivSpedPisCofinsF550Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("Data"))) Then TxtData = Trim(TblLivSpedPisCofinsF550Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("VlRecComp"))) Then TxtVlRecComp = MFormat(TblLivSpedPisCofinsF550Aux("VlRecComp"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("CstPis"))) Then TxtCstPis = Trim(TblLivSpedPisCofinsF550Aux("CstPis")) Else TxtCstPis = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("VlDescPis"))) Then TxtVlDescPis = MFormat(TblLivSpedPisCofinsF550Aux("VlDescPis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("VlBcPis"))) Then TxtVlBcPis = MFormat(TblLivSpedPisCofinsF550Aux("VlBcPis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("AliqPis"))) Then TxtAliqPis = MFormat(TblLivSpedPisCofinsF550Aux("AliqPis"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("VlPis"))) Then TxtVlPis = MFormat(TblLivSpedPisCofinsF550Aux("VlPis"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("CstCofins"))) Then TxtCstCofins = Trim(TblLivSpedPisCofinsF550Aux("CstCofins")) Else TxtCstCofins = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("VlDescCofins"))) Then TxtVlDescCofins = MFormat(TblLivSpedPisCofinsF550Aux("VlDescCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("VlBcCofins"))) Then TxtVlBcCofins = MFormat(TblLivSpedPisCofinsF550Aux("VlBcCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("AliqCofins"))) Then TxtAliqCofins = MFormat(TblLivSpedPisCofinsF550Aux("AliqCofins"), "999#,####")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("VlCofins"))) Then TxtVlCofins = MFormat(TblLivSpedPisCofinsF550Aux("VlCofins"), "999999999999#,##")
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("CodMod"))) Then TxtCodMod = Trim(TblLivSpedPisCofinsF550Aux("CodMod")) Else TxtCodMod = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("Cfop"))) Then TxtCfop = Trim(TblLivSpedPisCofinsF550Aux("Cfop")) Else TxtCfop = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("Conta"))) Then TxtConta = Trim(TblLivSpedPisCofinsF550Aux("Conta")) Else TxtConta = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("ContaContabil"))) Then TxtContaContabil = Trim(TblLivSpedPisCofinsF550Aux("ContaContabil")) Else TxtContaContabil = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("ContaDescricao"))) Then TxtContaDescricao = Trim(TblLivSpedPisCofinsF550Aux("ContaDescricao")) Else TxtContaDescricao = ""
    If Not (IsNull(TblLivSpedPisCofinsF550Aux("InfoCompl"))) Then TxtInfoCompl = Trim(TblLivSpedPisCofinsF550Aux("InfoCompl")) Else TxtInfoCompl = ""
    DescricaoEmpresa
    DescricaoCstPis
    DescricaoCstCofins
    DescricaoConta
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlRecComp": CpoTxt(NCpo) = TxtVlRecComp: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstPis": CpoTxt(NCpo) = TxtCstPis: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlDescPis": CpoTxt(NCpo) = TxtVlDescPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlBcPis": CpoTxt(NCpo) = TxtVlBcPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqPis": CpoTxt(NCpo) = TxtAliqPis: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlPis": CpoTxt(NCpo) = TxtVlPis: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CstCofins": CpoTxt(NCpo) = TxtCstCofins: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlDescCofins": CpoTxt(NCpo) = TxtVlDescCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlBcCofins": CpoTxt(NCpo) = TxtVlBcCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "AliqCofins": CpoTxt(NCpo) = TxtAliqCofins: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "VlCofins": CpoTxt(NCpo) = TxtVlCofins: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "CodMod": CpoTxt(NCpo) = TxtCodMod: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = TxtCfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Conta": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "A19"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaContabil": CpoTxt(NCpo) = TxtContaContabil: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContaDescricao": CpoTxt(NCpo) = TxtContaDescricao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "InfoCompl": CpoTxt(NCpo) = TxtInfoCompl: CpoMas(NCpo) = "A100"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivSpedPisCofinsF550 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivSpedPisCofinsF550(" + Chr(13)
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
        SQL = "UPDATE LivSpedPisCofinsF550 SET " + Chr(13)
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
    TxtVlRecComp = ""
    TxtCstPis = ""
    TxtVlDescPis = ""
    TxtVlBcPis = ""
    TxtAliqPis = ""
    TxtVlPis = ""
    TxtCstCofins = ""
    TxtVlDescCofins = ""
    TxtVlBcCofins = ""
    TxtAliqCofins = ""
    TxtVlCofins = ""
    TxtCodMod = ""
    TxtCfop = ""
    TxtConta = ""
    TxtContaContabil = ""
    TxtContaDescricao = ""
    TxtInfoCompl = ""
    LblEmpresaDescricao.Caption = ""
    LblCstPisDescricao.Caption = ""
    LblCstCofinsDescricao.Caption = ""
    LblContaDescricao.Caption = ""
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
        'If TxtVlRecComp  = "" Then TxtVlRecComp.SetFocus : Exit Sub
        'If TxtCstPis  = "" Then TxtCstPis.SetFocus : Exit Sub
        'If TxtVlDescPis  = "" Then TxtVlDescPis.SetFocus : Exit Sub
        'If TxtVlBcPis  = "" Then TxtVlBcPis.SetFocus : Exit Sub
        'If TxtAliqPis  = "" Then TxtAliqPis.SetFocus : Exit Sub
        'If TxtVlPis  = "" Then TxtVlPis.SetFocus : Exit Sub
        'If TxtCstCofins  = "" Then TxtCstCofins.SetFocus : Exit Sub
        'If TxtVlDescCofins  = "" Then TxtVlDescCofins.SetFocus : Exit Sub
        'If TxtVlBcCofins  = "" Then TxtVlBcCofins.SetFocus : Exit Sub
        'If TxtAliqCofins  = "" Then TxtAliqCofins.SetFocus : Exit Sub
        'If TxtVlCofins  = "" Then TxtVlCofins.SetFocus : Exit Sub
        'If TxtCodMod  = "" Then TxtCodMod.SetFocus : Exit Sub
        'If TxtCfop  = "" Then TxtCfop.SetFocus : Exit Sub
         If TxtConta = "" Then TxtConta.SetFocus: Exit Sub
         If TxtContaContabil <> "" And TxtContaDescricao = "" Then TxtContaDescricao.SetFocus: Exit Sub
         If TxtContaDescricao <> "" And TxtContaContabil = "" Then TxtContaContabil.SetFocus: Exit Sub
        'If TxtInfoCompl  = "" Then TxtInfoCompl.SetFocus : Exit Sub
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
        Imprimir.ReportFileName = CaminhoRelatorio + "LivSpedPisCofinsF550.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de LivSpedPisCofinsF550"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivSpedPisCofinsF550.Show
    End If
    If Button.Key = "CmdImportar" Then
        Importar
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
Private Sub Importar()
    Desativa_Botao
    FrmPrincipal.Visible = False
    Me.Hide
    Msg = MsgBox("Deseja importar lançamentos do período ???", vbQuestion + vbYesNo, "Atenção!")
    Me.Show
    DoEvents
    If Msg = vbNo Then
        Ativa_Botao
        FrmPrincipal.Visible = True
        Exit Sub
    End If
    '------------------------------------------------------------------------------------------------------------------
    Screen.MousePointer = vbHourglass
    '------------------------------------------------------------------------------------------------------------------
    SQL = " DELETE LivSpedPisCofinsF550" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data")))
    AbreTabela.SqlSELECT (SQL)
    '------------------------------------------------------------------------------------------------------------------
    SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + "                SELECT '5102' AS CFOP,'CF' AS Modelo,CstPis,AliquotaPis,AliquotaCofins,Sum(PisBase) AS PisBase,Sum(CofinsBase) AS CofinsBase,Sum(Pis) AS Pis,Sum(Cofins) AS Cofins,SUM(Total) AS Total" + Chr(13)
    SQL = SQL + "                FROM VendaEcfCupomItem" + Chr(13)
    SQL = SQL + "                WHERE Registro IN (SELECT Registro" + Chr(13)
    SQL = SQL + "                                   FROM VendaEcf" + Chr(13)
    SQL = SQL + "                                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                   AND   Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                                   )" + Chr(13)
    SQL = SQL + "                GROUP BY 'CF', CstPis,AliquotaPis,AliquotaCofins" + Chr(13)
    SQL = SQL + "                UNION ALL " + Chr(13)
    SQL = SQL + "                SELECT Cfop,'FE' AS Modelo,CstPis,AliquotaPis,AliquotaCofins,Sum(PisBase) AS PisBase,Sum(CofinsBase) AS CofinsBase,Sum(Pis) AS Pis,Sum(Cofins) AS Cofins,SUM(Total) AS Total" + Chr(13)
    SQL = SQL + "                FROM VendaPedidoItem" + Chr(13)
    SQL = SQL + "                WHERE Registro IN (SELECT Registro" + Chr(13)
    SQL = SQL + "                                   FROM VendaPedido" + Chr(13)
    SQL = SQL + "                                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                   AND   DataPedido BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                                   AND   EntSai = 'S'" + Chr(13)
    SQL = SQL + "                                  )" + Chr(13)
    SQL = SQL + "                AND Cfop <> '5929'" + Chr(13)
    SQL = SQL + "                GROUP BY Cfop,'FE', CstPis,AliquotaPis,AliquotaCofins" + Chr(13)
    SQL = SQL + "                )" + Chr(13)
    SQL = SQL + " ORDER BY CstPis,AliquotaPis,AliquotaCofins,Cfop"
    Set TblLivSpedPisCofins = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofins.EOF) Then
       TblLivSpedPisCofins.MoveFirst
       While Not (TblLivSpedPisCofins.EOF)
            Registro = MFormat(MVal(PSqlMaxReg("LivSpedPisCofinsF550", "Registro", TblWorkEmp("Empresa")) + 1), "##########")
            SQL = "INSERT INTO LivSpedPisCofinsF550 ("
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Data," + Chr(13)
            SQL = SQL + " VlRecComp," + Chr(13)
            SQL = SQL + " CstPis," + Chr(13)
            SQL = SQL + " VlDescPis," + Chr(13)
            SQL = SQL + " VlBcPis," + Chr(13)
            SQL = SQL + " AliqPis," + Chr(13)
            SQL = SQL + " VlPis," + Chr(13)
            SQL = SQL + " CstCofins," + Chr(13)
            SQL = SQL + " VlDescCofins," + Chr(13)
            SQL = SQL + " VlBcCofins," + Chr(13)
            SQL = SQL + " AliqCofins," + Chr(13)
            SQL = SQL + " VlCofins," + Chr(13)
            SQL = SQL + " CodMod," + Chr(13)
            SQL = SQL + " Cfop," + Chr(13)
            SQL = SQL + " Conta," + Chr(13)
            SQL = SQL + " InfoCompl)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
            SQL = SQL + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblLivSpedPisCofins("Total")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblLivSpedPisCofins("CstPis")) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblLivSpedPisCofins("PisBase")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblLivSpedPisCofins("AliquotaPis")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblLivSpedPisCofins("Pis")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblLivSpedPisCofins("CstPis")) + "," + Chr(13)
            SQL = SQL + MSqlNum(0) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblLivSpedPisCofins("CofinsBase")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblLivSpedPisCofins("AliquotaCofins")) + "," + Chr(13)
            SQL = SQL + MSqlNum(TblLivSpedPisCofins("Cofins")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblLivSpedPisCofins("Modelo")) + "," + Chr(13)
            SQL = SQL + MSqlStr(TblLivSpedPisCofins("Cfop")) + "," + Chr(13)
            SQL = SQL + MSqlStr("") + "," + Chr(13)
            SQL = SQL + MSqlStr("") + ")"
            AbreTabela.SqlSELECT (SQL)
            TblLivSpedPisCofins.MoveNext
       Wend
    End If
    Set TblLivSpedPisCofins = Nothing
    '------------------------------------------------------------------------------------------------------------------
    Screen.MousePointer = 0
    '------------------------------------------------------------------------------------------------------------------
    Ativa_Botao
    FrmPrincipal.Visible = True
    Exit Sub
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        If Registro <> TxtRegistro Then
            SQL = "SELECT Registro FROM CadLivSpedPisCofinsF550 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivSpedPisCofinsF550 = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivSpedPisCofinsF550.EOF) Then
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
    TblLivSpedPisCofinsF550.MoveFirst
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
    If TblLivSpedPisCofinsF550.BOF Then Exit Sub
    TblLivSpedPisCofinsF550.MovePrevious
    If TblLivSpedPisCofinsF550.BOF Then Exit Sub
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
    If TblLivSpedPisCofinsF550.EOF Then Exit Sub
    TblLivSpedPisCofinsF550.MoveNext
    If TblLivSpedPisCofinsF550.EOF Then Exit Sub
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
    TblLivSpedPisCofinsF550.MoveLast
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
    Navega.SelStart = TblLivSpedPisCofinsF550.AbsolutePosition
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
    TblLivSpedPisCofinsF550.MoveFirst
    TblLivSpedPisCofinsF550.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF550"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF550"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivSpedPisCofinsF550 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF550.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivSpedPisCofinsF550"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivSpedPisCofinsF550"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivSpedPisCofinsF550 = AbreTabela.SqlSELECT(SQL)
    TblLivSpedPisCofinsF550.MoveFirst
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
        SQL = "SELECT MAX(Registro) FROM LivSpedPisCofinsF550 WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblConsReg = AbreTabela.SqlSELECT(SQL)
        TxtRegistro = MFormat(MVal(TblConsReg(0)) + 1, "##########")
        Set TblConsReg = Nothing
        TxtRegistro = TblWorkEmp("Empresa") + Mid(TxtRegistro, 3)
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
        FrmGridLivSpedPisCofinsF550.Show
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
    TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "##########"), 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivSpedPisCofinsF550 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivSpedPisCofinsF550 = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivSpedPisCofinsF550.EOF) Then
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
Private Sub TxtVlRecComp_GotFocus()
    TxtVlRecComp.SelStart = 0
    TxtVlRecComp.SelLength = Len(TxtVlRecComp)
    TxtVlRecComp.BackColor = &H80000016
End Sub
Private Sub TxtVlRecComp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlRecComp_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlRecComp_LostFocus()
    TxtVlRecComp.BackColor = &H80000005
    If Len(TxtVlRecComp) <> 0 Then
        TxtVlRecComp = MFormat(TxtVlRecComp, "999999999999#,##")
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
    Okk = False
    If TxtCstPis >= "01" And TxtCstPis <= "09" Then Okk = True
    If TxtCstPis = "49" Or TxtCstPis = "99" Then Okk = True
    If Okk = False Then
        MsgBox "Informar CstPis Somente de Saída 01/09 ou 49-99", vbExclamation, "Atenção"
        TxtCstPis = ""
        TxtCstPis.SetFocus
        Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstPis)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstPisDescricao.Caption = TblCons("Descricao")
    Else
        LblCstPisDescricao.Caption = ""
        If TxtCstPis <> "" Then
            MsgBox "CstPis Não Cadastrado", vbExclamation, "Atenção"
            TxtCstPis = ""
            TxtCstPis.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVlDescPis_GotFocus()
    TxtVlDescPis.SelStart = 0
    TxtVlDescPis.SelLength = Len(TxtVlDescPis)
    TxtVlDescPis.BackColor = &H80000016
End Sub
Private Sub TxtVlDescPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlDescPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlDescPis_LostFocus()
    TxtVlDescPis.BackColor = &H80000005
    If Len(TxtVlDescPis) <> 0 Then
        TxtVlDescPis = MFormat(TxtVlDescPis, "999999999999#,##")
    End If
End Sub
Private Sub TxtVlBcPis_GotFocus()
    TxtVlBcPis.SelStart = 0
    TxtVlBcPis.SelLength = Len(TxtVlBcPis)
    TxtVlBcPis.BackColor = &H80000016
End Sub
Private Sub TxtVlBcPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlBcPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlBcPis_LostFocus()
    TxtVlBcPis.BackColor = &H80000005
    If Len(TxtVlBcPis) <> 0 Then
        TxtVlBcPis = MFormat(TxtVlBcPis, "999999999999#,##")
    End If
    TxtVlPis = MFormat(MVal(TxtVlBcPis) * MVal(TxtAliqPis) / 100, "999999999999#,##")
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
    TxtVlPis = MFormat(MVal(TxtVlBcPis) * MVal(TxtAliqPis) / 100, "999999999999#,##")
End Sub
Private Sub TxtVlPis_GotFocus()
    TxtVlPis.SelStart = 0
    TxtVlPis.SelLength = Len(TxtVlPis)
    TxtVlPis.BackColor = &H80000016
End Sub
Private Sub TxtVlPis_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlPis_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlPis_LostFocus()
    TxtVlPis.BackColor = &H80000005
    If Len(TxtVlPis) <> 0 Then
        TxtVlPis = MFormat(TxtVlPis, "999999999999#,##")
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
    Okk = False
    If TxtCstCofins >= "01" And TxtCstCofins <= "09" Then Okk = True
    If TxtCstCofins = "49" Or TxtCstCofins = "99" Then Okk = True
    If Okk = False Then
        MsgBox "Informar CstCofins Somente de Saída 01/09 ou 49-99", vbExclamation, "Atenção"
        TxtCstCofins = ""
        TxtCstCofins.SetFocus
        Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM LivSTributariaPisCofins WHERE Codigo = " + MSqlStr(TxtCstCofins)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCstCofinsDescricao.Caption = TblCons("Descricao")
    Else
        LblCstCofinsDescricao.Caption = ""
        If TxtCstCofins <> "" Then
            MsgBox "CstCofins Não Cadastrado", vbExclamation, "Atenção"
            TxtCstCofins = ""
            TxtCstCofins.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtVlDescCofins_GotFocus()
    TxtVlDescCofins.SelStart = 0
    TxtVlDescCofins.SelLength = Len(TxtVlDescCofins)
    TxtVlDescCofins.BackColor = &H80000016
End Sub
Private Sub TxtVlDescCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlDescCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlDescCofins_LostFocus()
    TxtVlDescCofins.BackColor = &H80000005
    If Len(TxtVlDescCofins) <> 0 Then
        TxtVlDescCofins = MFormat(TxtVlDescCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtVlBcCofins_GotFocus()
    TxtVlBcCofins.SelStart = 0
    TxtVlBcCofins.SelLength = Len(TxtVlBcCofins)
    TxtVlBcCofins.BackColor = &H80000016
End Sub
Private Sub TxtVlBcCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlBcCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlBcCofins_LostFocus()
    TxtVlBcCofins.BackColor = &H80000005
    If Len(TxtVlBcCofins) <> 0 Then
        TxtVlBcCofins = MFormat(TxtVlBcCofins, "999999999999#,##")
    End If
    TxtVlCofins = MFormat(MVal(TxtVlBcCofins) * MVal(TxtAliqCofins) / 100, "999999999999#,##")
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
    TxtVlCofins = MFormat(MVal(TxtVlBcCofins) * MVal(TxtAliqCofins) / 100, "999999999999#,##")
End Sub
Private Sub TxtVlCofins_GotFocus()
    TxtVlCofins.SelStart = 0
    TxtVlCofins.SelLength = Len(TxtVlCofins)
    TxtVlCofins.BackColor = &H80000016
End Sub
Private Sub TxtVlCofins_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVlCofins_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVlCofins_LostFocus()
    TxtVlCofins.BackColor = &H80000005
    If Len(TxtVlCofins) <> 0 Then
        TxtVlCofins = MFormat(TxtVlCofins, "999999999999#,##")
    End If
End Sub
Private Sub TxtCodMod_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodMod.SelStart = 0
    TxtCodMod.SelLength = Len(TxtCodMod)
    TxtCodMod.BackColor = &H80000016
End Sub
Private Sub TxtCodMod_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodMod = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodMod
        Transfer = "Modelo"
        FrmGridCobDocTipo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodMod_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCodMod_LostFocus()
    TxtCodMod.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodMod) <> 0 Then
        TxtCodMod = MFormat(TxtCodMod, "##")
    End If
End Sub
Private Sub TxtCfop_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCfop
        FrmGridCfop.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        TxtCfop = MFormat(TxtCfop, "####")
    End If
End Sub
Private Sub TxtConta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConta = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtConta
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = 1: Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtConta) <> 0 Then
        DescricaoConta
    End If
End Sub
Private Sub DescricaoConta()
    If TxtConta = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtConta)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaDescricao.Caption = TblCons("Descricao")
    Else
        LblContaDescricao.Caption = ""
        If TxtConta <> "" Then
            MsgBox "Conta Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtConta = ""
            TxtConta.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtContaContabil_GotFocus()
   'MensStatusBar "[F1]-Grid"
    TxtContaContabil.SelStart = 0
    TxtContaContabil.SelLength = Len(TxtContaContabil)
    TxtContaContabil.BackColor = &H80000016
End Sub
Private Sub TxtContaContabil_KeyDown(KeyCode As Integer, Shift As Integer)
   'If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
   '    TxtContaContabil = ""
   '    FocoPoint = True
   '    FGrid = True
   '    Set Foco = Me.TxtContaContabil
   '    FrmGridContSpedEcfPlano.Show
   'End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaContabil_LostFocus()
    TxtContaContabil.BackColor = &H80000005
    MensStatusBar ""
    If Trim(TxtContaContabil) = "" Then
       TxtContaContabilDescricao = ""
    End If
End Sub
Private Sub TxtContaDescricao_GotFocus()
    TxtContaDescricao.SelStart = 0
    TxtContaDescricao.SelLength = Len(TxtContaDescricao)
    TxtContaDescricao.BackColor = &H80000016
End Sub
Private Sub TxtContaDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao_LostFocus()
    TxtContaDescricao.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtInfoCompl_GotFocus()
    TxtInfoCompl.SelStart = 0
    TxtInfoCompl.SelLength = Len(TxtInfoCompl)
    TxtInfoCompl.BackColor = &H80000016
End Sub
Private Sub TxtInfoCompl_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInfoCompl_KeyPress(KeyAscii As Integer)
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
Private Sub TxtInfoCompl_LostFocus()
    TxtInfoCompl.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
