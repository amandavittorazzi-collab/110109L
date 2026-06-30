VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContTxRxGrupo 
   Caption         =   "Cadastro de Grupos Integração Terceiros"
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
   Icon            =   "FrmContTxRxGrupo.frx":0000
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
      Top             =   450
      Width           =   11355
      Begin VB.TextBox TxtSped10 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   46
         Top             =   4000
         Width           =   3405
      End
      Begin VB.TextBox TxtSped09 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   42
         Top             =   3650
         Width           =   3405
      End
      Begin VB.TextBox TxtSped08 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   38
         Top             =   3300
         Width           =   3405
      End
      Begin VB.TextBox TxtSped07 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   34
         Top             =   2950
         Width           =   3405
      End
      Begin VB.TextBox TxtSped06 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   30
         Top             =   2600
         Width           =   3405
      End
      Begin VB.TextBox TxtSped05 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   26
         Top             =   2250
         Width           =   3405
      End
      Begin VB.TextBox TxtSped04 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   22
         Top             =   1900
         Width           =   3405
      End
      Begin VB.TextBox TxtSped03 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   18
         Top             =   1550
         Width           =   3405
      End
      Begin VB.TextBox TxtSped02 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   14
         Top             =   1200
         Width           =   3405
      End
      Begin VB.TextBox TxtSped01 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7860
         MaxLength       =   40
         TabIndex        =   10
         Top             =   850
         Width           =   3405
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1000
         MaxLength       =   2
         TabIndex        =   2
         Top             =   250
         Width           =   420
      End
      Begin VB.TextBox TxtGrupo01 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   7
         Top             =   850
         Width           =   720
      End
      Begin VB.TextBox TxtTabela01 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   9
         Top             =   850
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo02 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   11
         Top             =   1200
         Width           =   720
      End
      Begin VB.TextBox TxtTabela02 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   13
         Top             =   1200
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo03 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   15
         Top             =   1550
         Width           =   720
      End
      Begin VB.TextBox TxtTabela03 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   17
         Top             =   1550
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo04 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   19
         Top             =   1900
         Width           =   720
      End
      Begin VB.TextBox TxtTabela04 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   21
         Top             =   1900
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo05 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   23
         Top             =   2250
         Width           =   720
      End
      Begin VB.TextBox TxtTabela05 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   25
         Top             =   2250
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo06 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   27
         Top             =   2600
         Width           =   720
      End
      Begin VB.TextBox TxtTabela06 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   29
         Top             =   2600
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo07 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   31
         Top             =   2950
         Width           =   720
      End
      Begin VB.TextBox TxtTabela07 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   33
         Top             =   2950
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo08 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   35
         Top             =   3300
         Width           =   720
      End
      Begin VB.TextBox TxtTabela08 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   37
         Top             =   3300
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo09 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   39
         Top             =   3650
         Width           =   720
      End
      Begin VB.TextBox TxtTabela09 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   41
         Top             =   3650
         Width           =   2770
      End
      Begin VB.TextBox TxtGrupo10 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         MaxLength       =   6
         TabIndex        =   43
         Top             =   4000
         Width           =   720
      End
      Begin VB.TextBox TxtTabela10 
         Height          =   315
         Left            =   5070
         MaxLength       =   30
         TabIndex        =   45
         Top             =   4000
         Width           =   2770
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   47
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
         TabIndex        =   48
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContTxRxGrupo.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   49
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContTxRxGrupo.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   50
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
         TabIndex        =   51
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContTxRxGrupo.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   52
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContTxRxGrupo.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   53
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContTxRxGrupo.frx":2052
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   5535
         TabIndex        =   54
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptGrupo01 
         Caption         =   "Grupo01"
         Height          =   315
         Left            =   7360
         TabIndex        =   55
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10740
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
         Left            =   90
         Top             =   5520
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
               Picture         =   "FrmContTxRxGrupo.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContTxRxGrupo.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   57
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContTxRxGrupo.frx":4A16
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "CONTA SPED / CONTA SPED ECF"
         Height          =   210
         Left            =   7860
         TabIndex        =   58
         Top             =   600
         Width           =   2415
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1500
         TabIndex        =   3
         Top             =   250
         Width           =   5895
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "DESCRIÇÃO"
         Height          =   210
         Left            =   900
         TabIndex        =   5
         Top             =   600
         Width           =   885
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "TABELA/FILTRO POR [ ]"
         Height          =   210
         Left            =   5070
         TabIndex        =   6
         Top             =   600
         Width           =   1725
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "GRUPO"
         Height          =   210
         Left            =   150
         TabIndex        =   4
         Top             =   600
         Width           =   540
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   180
         TabIndex        =   1
         Top             =   250
         Width           =   720
      End
      Begin VB.Label LblGrupo01Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   8
         Top             =   855
         Width           =   4175
      End
      Begin VB.Label LblGrupo02Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   12
         Top             =   1200
         Width           =   4175
      End
      Begin VB.Label LblGrupo03Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   16
         Top             =   1545
         Width           =   4175
      End
      Begin VB.Label LblGrupo04Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   20
         Top             =   1905
         Width           =   4175
      End
      Begin VB.Label LblGrupo05Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   24
         Top             =   2250
         Width           =   4175
      End
      Begin VB.Label LblGrupo06Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   28
         Top             =   2595
         Width           =   4175
      End
      Begin VB.Label LblGrupo07Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   32
         Top             =   2955
         Width           =   4175
      End
      Begin VB.Label LblGrupo08Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   36
         Top             =   3300
         Width           =   4175
      End
      Begin VB.Label LblGrupo09Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   40
         Top             =   3645
         Width           =   4175
      End
      Begin VB.Label LblGrupo10Descricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   900
         TabIndex        =   44
         Top             =   4005
         Width           =   4175
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   56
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
         NumButtons      =   7
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmContTxRxGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblContTxRxGrupo As Recordset
Dim TblContTxRxGrupoAux As Recordset
Dim Empresa As String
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
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptEmpresa.Visible = False
    OptGrupo01.Visible = False
    OptEmpresa.Value = False
    OptGrupo01.Value = False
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
    Ativa_Campos
    Limpa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtEmpresa.Enabled = True
    TxtGrupo01.Enabled = True
    TxtTabela01.Enabled = True
    TxtGrupo02.Enabled = True
    TxtTabela02.Enabled = True
    TxtGrupo03.Enabled = True
    TxtTabela03.Enabled = True
    TxtGrupo04.Enabled = True
    TxtTabela04.Enabled = True
    TxtGrupo05.Enabled = True
    TxtTabela05.Enabled = True
    TxtGrupo06.Enabled = True
    TxtTabela06.Enabled = True
    TxtGrupo07.Enabled = True
    TxtTabela07.Enabled = True
    TxtGrupo08.Enabled = True
    TxtTabela08.Enabled = True
    TxtGrupo09.Enabled = True
    TxtTabela09.Enabled = True
    TxtGrupo10.Enabled = True
    TxtTabela10.Enabled = True
    TxtSped01.Enabled = True
    TxtSped02.Enabled = True
    TxtSped03.Enabled = True
    TxtSped04.Enabled = True
    TxtSped05.Enabled = True
    TxtSped06.Enabled = True
    TxtSped07.Enabled = True
    TxtSped08.Enabled = True
    TxtSped09.Enabled = True
    TxtSped10.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtEmpresa.Enabled = False
    TxtGrupo01.Enabled = False
    TxtTabela01.Enabled = False
    TxtSped01.Enabled = False
    TxtGrupo02.Enabled = False
    TxtTabela02.Enabled = False
    TxtSped02.Enabled = False
    TxtGrupo03.Enabled = False
    TxtTabela03.Enabled = False
    TxtSped03.Enabled = False
    TxtGrupo04.Enabled = False
    TxtTabela04.Enabled = False
    TxtSped04.Enabled = False
    TxtGrupo05.Enabled = False
    TxtTabela05.Enabled = False
    TxtSped05.Enabled = False
    TxtGrupo06.Enabled = False
    TxtTabela06.Enabled = False
    TxtSped06.Enabled = False
    TxtGrupo07.Enabled = False
    TxtTabela07.Enabled = False
    TxtSped07.Enabled = False
    TxtGrupo08.Enabled = False
    TxtTabela08.Enabled = False
    TxtSped08.Enabled = False
    TxtGrupo09.Enabled = False
    TxtTabela09.Enabled = False
    TxtSped09.Enabled = False
    TxtGrupo10.Enabled = False
    TxtTabela10.Enabled = False
    TxtSped10.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContTxRxGrupo.EOF Or TblContTxRxGrupo.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContTxRxGrupo WHERE Empresa = " + MSqlStr(TblContTxRxGrupo("Empresa"))
    Set TblContTxRxGrupoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContTxRxGrupoAux("Empresa"))) Then TxtEmpresa = Trim(TblContTxRxGrupoAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo01"))) Then TxtGrupo01 = Trim(TblContTxRxGrupoAux("Grupo01")) Else TxtGrupo01 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela01"))) Then TxtTabela01 = Trim(TblContTxRxGrupoAux("Tabela01")) Else TxtTabela01 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped01"))) Then TxtSped01 = Trim(TblContTxRxGrupoAux("Sped01")) Else TxtSped01 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo02"))) Then TxtGrupo02 = Trim(TblContTxRxGrupoAux("Grupo02")) Else TxtGrupo02 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela02"))) Then TxtTabela02 = Trim(TblContTxRxGrupoAux("Tabela02")) Else TxtTabela02 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped02"))) Then TxtSped02 = Trim(TblContTxRxGrupoAux("Sped02")) Else TxtSped02 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo03"))) Then TxtGrupo03 = Trim(TblContTxRxGrupoAux("Grupo03")) Else TxtGrupo03 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela03"))) Then TxtTabela03 = Trim(TblContTxRxGrupoAux("Tabela03")) Else TxtTabela03 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped03"))) Then TxtSped03 = Trim(TblContTxRxGrupoAux("Sped03")) Else TxtSped03 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo04"))) Then TxtGrupo04 = Trim(TblContTxRxGrupoAux("Grupo04")) Else TxtGrupo04 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela04"))) Then TxtTabela04 = Trim(TblContTxRxGrupoAux("Tabela04")) Else TxtTabela04 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped04"))) Then TxtSped04 = Trim(TblContTxRxGrupoAux("Sped04")) Else TxtSped04 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo05"))) Then TxtGrupo05 = Trim(TblContTxRxGrupoAux("Grupo05")) Else TxtGrupo05 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela05"))) Then TxtTabela05 = Trim(TblContTxRxGrupoAux("Tabela05")) Else TxtTabela05 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped05"))) Then TxtSped05 = Trim(TblContTxRxGrupoAux("Sped05")) Else TxtSped05 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo06"))) Then TxtGrupo06 = Trim(TblContTxRxGrupoAux("Grupo06")) Else TxtGrupo06 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela06"))) Then TxtTabela06 = Trim(TblContTxRxGrupoAux("Tabela06")) Else TxtTabela06 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped06"))) Then TxtSped06 = Trim(TblContTxRxGrupoAux("Sped06")) Else TxtSped06 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo07"))) Then TxtGrupo07 = Trim(TblContTxRxGrupoAux("Grupo07")) Else TxtGrupo07 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela07"))) Then TxtTabela07 = Trim(TblContTxRxGrupoAux("Tabela07")) Else TxtTabela07 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped07"))) Then TxtSped07 = Trim(TblContTxRxGrupoAux("Sped07")) Else TxtSped07 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo08"))) Then TxtGrupo08 = Trim(TblContTxRxGrupoAux("Grupo08")) Else TxtGrupo08 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela08"))) Then TxtTabela08 = Trim(TblContTxRxGrupoAux("Tabela08")) Else TxtTabela08 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped08"))) Then TxtSped08 = Trim(TblContTxRxGrupoAux("Sped08")) Else TxtSped08 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo09"))) Then TxtGrupo09 = Trim(TblContTxRxGrupoAux("Grupo09")) Else TxtGrupo09 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela09"))) Then TxtTabela09 = Trim(TblContTxRxGrupoAux("Tabela09")) Else TxtTabela09 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped09"))) Then TxtSped09 = Trim(TblContTxRxGrupoAux("Sped09")) Else TxtSped09 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Grupo10"))) Then TxtGrupo10 = Trim(TblContTxRxGrupoAux("Grupo10")) Else TxtGrupo10 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Tabela10"))) Then TxtTabela10 = Trim(TblContTxRxGrupoAux("Tabela10")) Else TxtTabela10 = ""
    If Not (IsNull(TblContTxRxGrupoAux("Sped10"))) Then TxtSped10 = Trim(TblContTxRxGrupoAux("Sped10")) Else TxtSped10 = ""
    DescricaoGrupo01
    DescricaoGrupo02
    DescricaoGrupo03
    DescricaoGrupo04
    DescricaoGrupo05
    DescricaoGrupo06
    DescricaoGrupo07
    DescricaoGrupo08
    DescricaoGrupo09
    DescricaoGrupo10
    Empresa = TxtEmpresa
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtEmpresa = "" Then Exit Sub
    Classificar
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo01": CpoTxt(NCpo) = TxtGrupo01: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela01": CpoTxt(NCpo) = TxtTabela01: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo02": CpoTxt(NCpo) = TxtGrupo02: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela02": CpoTxt(NCpo) = TxtTabela02: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo03": CpoTxt(NCpo) = TxtGrupo03: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela03": CpoTxt(NCpo) = TxtTabela03: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo04": CpoTxt(NCpo) = TxtGrupo04: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela04": CpoTxt(NCpo) = TxtTabela04: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo05": CpoTxt(NCpo) = TxtGrupo05: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela05": CpoTxt(NCpo) = TxtTabela05: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo06": CpoTxt(NCpo) = TxtGrupo06: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela06": CpoTxt(NCpo) = TxtTabela06: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo07": CpoTxt(NCpo) = TxtGrupo07: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela07": CpoTxt(NCpo) = TxtTabela07: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo08": CpoTxt(NCpo) = TxtGrupo08: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela08": CpoTxt(NCpo) = TxtTabela08: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo09": CpoTxt(NCpo) = TxtGrupo09: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela09": CpoTxt(NCpo) = TxtTabela09: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo10": CpoTxt(NCpo) = TxtGrupo10: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Tabela10": CpoTxt(NCpo) = TxtTabela10: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped01": CpoTxt(NCpo) = TxtSped01: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped02": CpoTxt(NCpo) = TxtSped02: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped03": CpoTxt(NCpo) = TxtSped03: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped04": CpoTxt(NCpo) = TxtSped04: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped05": CpoTxt(NCpo) = TxtSped05: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped06": CpoTxt(NCpo) = TxtSped06: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped07": CpoTxt(NCpo) = TxtSped07: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped08": CpoTxt(NCpo) = TxtSped08: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped09": CpoTxt(NCpo) = TxtSped09: CpoMas(NCpo) = "A40"
    NCpo = NCpo + 1: Cpo(NCpo) = "Sped10": CpoTxt(NCpo) = TxtSped10: CpoMas(NCpo) = "A40"
    
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContTxRxGrupo WHERE Empresa = " + MSqlStr(TxtEmpresa)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO ContTxRxGrupo(" + Chr(13)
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
        SQL = "UPDATE ContTxRxGrupo SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Empresa = " + MSqlStr(Empresa)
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
    If TxtEmpresa = "" Then Exit Sub
    FocoPoint = False
    TxtEmpresa = ""
    TxtGrupo01 = ""
    TxtTabela01 = ""
    TxtGrupo02 = ""
    TxtTabela02 = ""
    TxtGrupo03 = ""
    TxtTabela03 = ""
    TxtGrupo04 = ""
    TxtTabela04 = ""
    TxtGrupo05 = ""
    TxtTabela05 = ""
    TxtGrupo06 = ""
    TxtTabela06 = ""
    TxtGrupo07 = ""
    TxtTabela07 = ""
    TxtGrupo08 = ""
    TxtTabela08 = ""
    TxtGrupo09 = ""
    TxtTabela09 = ""
    TxtGrupo10 = ""
    TxtTabela10 = ""
    TxtSped01 = ""
    TxtSped02 = ""
    TxtSped03 = ""
    TxtSped04 = ""
    TxtSped05 = ""
    TxtSped06 = ""
    TxtSped07 = ""
    TxtSped08 = ""
    TxtSped09 = ""
    TxtSped10 = ""
    LblGrupo01Descricao.Caption = ""
    LblGrupo02Descricao.Caption = ""
    LblGrupo03Descricao.Caption = ""
    LblGrupo04Descricao.Caption = ""
    LblGrupo05Descricao.Caption = ""
    LblGrupo06Descricao.Caption = ""
    LblGrupo07Descricao.Caption = ""
    LblGrupo08Descricao.Caption = ""
    LblGrupo09Descricao.Caption = ""
    LblGrupo10Descricao.Caption = ""
    FocoPoint = False
    TxtEmpresa.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        'If TxtEmpresa  = "" Then TxtEmpresa.SetFocus : Exit Sub
        'If TxtGrupo01  = "" Then TxtGrupo01.SetFocus : Exit Sub
        'If TxtTabela01  = "" Then TxtTabela01.SetFocus : Exit Sub
        'If TxtGrupo02  = "" Then TxtGrupo02.SetFocus : Exit Sub
        'If TxtTabela02  = "" Then TxtTabela02.SetFocus : Exit Sub
        'If TxtGrupo03  = "" Then TxtGrupo03.SetFocus : Exit Sub
        'If TxtTabela03  = "" Then TxtTabela03.SetFocus : Exit Sub
        'If TxtGrupo04  = "" Then TxtGrupo04.SetFocus : Exit Sub
        'If TxtTabela04  = "" Then TxtTabela04.SetFocus : Exit Sub
        'If TxtGrupo05  = "" Then TxtGrupo05.SetFocus : Exit Sub
        'If TxtTabela05  = "" Then TxtTabela05.SetFocus : Exit Sub
        'If TxtGrupo06  = "" Then TxtGrupo06.SetFocus : Exit Sub
        'If TxtTabela06  = "" Then TxtTabela06.SetFocus : Exit Sub
        'If TxtGrupo07  = "" Then TxtGrupo07.SetFocus : Exit Sub
        'If TxtTabela07  = "" Then TxtTabela07.SetFocus : Exit Sub
        'If TxtGrupo08  = "" Then TxtGrupo08.SetFocus : Exit Sub
        'If TxtTabela08  = "" Then TxtTabela08.SetFocus : Exit Sub
        'If TxtGrupo09  = "" Then TxtGrupo09.SetFocus : Exit Sub
        'If TxtTabela09  = "" Then TxtTabela09.SetFocus : Exit Sub
        'If TxtGrupo10  = "" Then TxtGrupo10.SetFocus : Exit Sub
        'If TxtTabela10  = "" Then TxtTabela10.SetFocus : Exit Sub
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
        TxtEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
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
        TxtEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtEmpresa.SetFocus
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
        OptEmpresa.Visible = True
        OptGrupo01.Visible = True
        Navega.Visible = True
        DoEvents
        OptEmpresa.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContTxRxGrupo.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContTxRxGrupo"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContTxRxGrupo.Show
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
        If Empresa <> TxtEmpresa Then
            SQL = "SELECT Empresa FROM CadContTxRxGrupo WHERE Empresa = " + MSqlStr(TxtEmpresa)
            Set TblContTxRxGrupo = AbreTabela.SqlSELECT(SQL)
            If Not (TblContTxRxGrupo.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtEmpresa.SetFocus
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
    'OptEmpresa_Click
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
    TxtEmpresa.SetFocus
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
    TblContTxRxGrupo.MoveFirst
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
    If TblContTxRxGrupo.BOF Then Exit Sub
    TblContTxRxGrupo.MovePrevious
    If TblContTxRxGrupo.BOF Then Exit Sub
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
    If TblContTxRxGrupo.EOF Then Exit Sub
    TblContTxRxGrupo.MoveNext
    If TblContTxRxGrupo.EOF Then Exit Sub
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
Private Sub TxtSped01_GotFocus()
    TxtSped01.SelStart = 0
    TxtSped01.SelLength = Len(TxtSped01)
    TxtSped01.BackColor = &H80000016
End Sub
Private Sub TxtSped01_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped01_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped01_LostFocus()
    TxtSped01.BackColor = &H80000005
End Sub
Private Sub TxtSped02_GotFocus()
    TxtSped02.SelStart = 0
    TxtSped02.SelLength = Len(TxtSped02)
    TxtSped02.BackColor = &H80000016
End Sub
Private Sub TxtSped02_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped02_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped02_LostFocus()
    TxtSped02.BackColor = &H80000005
End Sub
Private Sub TxtSped03_GotFocus()
    TxtSped03.SelStart = 0
    TxtSped03.SelLength = Len(TxtSped03)
    TxtSped03.BackColor = &H80000016
End Sub
Private Sub TxtSped03_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped03_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped03_LostFocus()
    TxtSped03.BackColor = &H80000005
End Sub
Private Sub TxtSped04_GotFocus()
    TxtSped04.SelStart = 0
    TxtSped04.SelLength = Len(TxtSped04)
    TxtSped04.BackColor = &H80000016
End Sub
Private Sub TxtSped04_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped04_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped04_LostFocus()
    TxtSped04.BackColor = &H80000005
End Sub
Private Sub TxtSped05_GotFocus()
    TxtSped05.SelStart = 0
    TxtSped05.SelLength = Len(TxtSped05)
    TxtSped05.BackColor = &H80000016
End Sub
Private Sub TxtSped05_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped05_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped05_LostFocus()
    TxtSped05.BackColor = &H80000005
End Sub
Private Sub TxtSped06_GotFocus()
    TxtSped06.SelStart = 0
    TxtSped06.SelLength = Len(TxtSped06)
    TxtSped06.BackColor = &H80000016
End Sub
Private Sub TxtSped06_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped06_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped06_LostFocus()
    TxtSped06.BackColor = &H80000005
End Sub
Private Sub TxtSped07_GotFocus()
    TxtSped07.SelStart = 0
    TxtSped07.SelLength = Len(TxtSped07)
    TxtSped07.BackColor = &H80000016
End Sub
Private Sub TxtSped07_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped07_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped07_LostFocus()
    TxtSped07.BackColor = &H80000005
End Sub
Private Sub TxtSped08_GotFocus()
    TxtSped08.SelStart = 0
    TxtSped08.SelLength = Len(TxtSped06)
    TxtSped08.BackColor = &H80000016
End Sub
Private Sub TxtSped08_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped08_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped08_LostFocus()
    TxtSped08.BackColor = &H80000005
End Sub
Private Sub TxtSped09_GotFocus()
    TxtSped09.SelStart = 0
    TxtSped09.SelLength = Len(TxtSped09)
    TxtSped09.BackColor = &H80000016
End Sub
Private Sub TxtSped09_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped09_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped09_LostFocus()
    TxtSped09.BackColor = &H80000005
End Sub
Private Sub TxtSped10_GotFocus()
    TxtSped10.SelStart = 0
    TxtSped10.SelLength = Len(TxtSped10)
    TxtSped10.BackColor = &H80000016
End Sub
Private Sub TxtSped10_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSped10_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSped10_LostFocus()
    TxtSped10.BackColor = &H80000005
End Sub
Private Sub Ultimo_Click()
    On Error Resume Next
    TblContTxRxGrupo.MoveLast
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
    Navega.SelStart = TblContTxRxGrupo.AbsolutePosition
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
    TblContTxRxGrupo.MoveFirst
    TblContTxRxGrupo.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContTxRxGrupo"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM ContTxRxGrupo"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblContTxRxGrupo = AbreTabela.SqlSELECT(SQL)
    TblContTxRxGrupo.MoveFirst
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
Private Sub OptGrupo01_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContTxRxGrupo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Empresa FROM ContTxRxGrupo"
    SQ = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Grupo01"
    Set TblContTxRxGrupo = AbreTabela.SqlSELECT(SQL)
    TblContTxRxGrupo.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptGrupo01_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtEmpresa_GotFocus()
    If Opcao = "" Then Exit Sub
    TxtEmpresa.Locked = True
    TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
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
        If TxtEmpresa = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtEmpresa = "" Then Exit Sub
    TxtEmpresa = MFormat(TxtEmpresa, "##")
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    SQL = "SELECT Empresa FROM ContTxRxGrupo WHERE Empresa = " + MSqlStr(TxtEmpresa)
    Set TblContTxRxGrupo = AbreTabela.SqlSELECT(SQL)
    If Not (TblContTxRxGrupo.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtEmpresa.SetFocus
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
            TxtEmpresa.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub DescricaoEmpresa()
    If TxtEmpresa = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT Nome FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = TblCons("Nome")
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtGrupo01_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo01.SelStart = 0
    TxtGrupo01.SelLength = Len(TxtGrupo01)
    TxtGrupo01.BackColor = &H80000016
End Sub
Private Sub TxtGrupo01_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo01 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo01
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo01_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo01_LostFocus()
    TxtGrupo01.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo01) <> 0 Then
        TxtGrupo01 = MFormat(TxtGrupo01, "######")
        DescricaoGrupo01
    Else
        LblGrupo01Descricao.Caption = ""
        TxtTabela01 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo01()
    If TxtGrupo01 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo01)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo01Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo01Descricao.Caption = ""
        If TxtGrupo01 <> "" Then
            MsgBox "Grupo01 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo01 = ""
            TxtGrupo01.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela01_GotFocus()
    TxtTabela01.SelStart = 0
    TxtTabela01.SelLength = Len(TxtTabela01)
    TxtTabela01.BackColor = &H80000016
End Sub
Private Sub TxtTabela01_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela01_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela01_LostFocus()
    TxtTabela01.BackColor = &H80000005
End Sub
Private Sub TxtGrupo02_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo02.SelStart = 0
    TxtGrupo02.SelLength = Len(TxtGrupo02)
    TxtGrupo02.BackColor = &H80000016
End Sub
Private Sub TxtGrupo02_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo02 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo02
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo02_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo02_LostFocus()
    TxtGrupo02.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo02) <> 0 Then
        TxtGrupo02 = MFormat(TxtGrupo02, "######")
        DescricaoGrupo02
    Else
        LblGrupo02Descricao.Caption = ""
        TxtTabela02 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo02()
    If TxtGrupo02 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo02)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo02Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo02Descricao.Caption = ""
        If TxtGrupo02 <> "" Then
            MsgBox "Grupo02 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo02 = ""
            TxtGrupo02.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela02_GotFocus()
    TxtTabela02.SelStart = 0
    TxtTabela02.SelLength = Len(TxtTabela02)
    TxtTabela02.BackColor = &H80000016
End Sub
Private Sub TxtTabela02_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela02_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela02_LostFocus()
    TxtTabela02.BackColor = &H80000005
End Sub
Private Sub TxtGrupo03_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo03.SelStart = 0
    TxtGrupo03.SelLength = Len(TxtGrupo03)
    TxtGrupo03.BackColor = &H80000016
End Sub
Private Sub TxtGrupo03_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo03 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo03
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo03_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo03_LostFocus()
    TxtGrupo03.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo03) <> 0 Then
        TxtGrupo03 = MFormat(TxtGrupo03, "######")
        DescricaoGrupo03
    Else
        LblGrupo03Descricao.Caption = ""
        TxtTabela03 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo03()
    If TxtGrupo03 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo03)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo03Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo03Descricao.Caption = ""
        If TxtGrupo03 <> "" Then
            MsgBox "Grupo03 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo03 = ""
            TxtGrupo03.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela03_GotFocus()
    TxtTabela03.SelStart = 0
    TxtTabela03.SelLength = Len(TxtTabela03)
    TxtTabela03.BackColor = &H80000016
End Sub
Private Sub TxtTabela03_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela03_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela03_LostFocus()
    TxtTabela03.BackColor = &H80000005
End Sub
Private Sub TxtGrupo04_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo04.SelStart = 0
    TxtGrupo04.SelLength = Len(TxtGrupo04)
    TxtGrupo04.BackColor = &H80000016
End Sub
Private Sub TxtGrupo04_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo04 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo04
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo04_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo04_LostFocus()
    TxtGrupo04.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo04) <> 0 Then
        TxtGrupo04 = MFormat(TxtGrupo04, "######")
        DescricaoGrupo04
    Else
        LblGrupo04Descricao.Caption = ""
        TxtTabela04 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo04()
    If TxtGrupo04 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo04)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo04Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo04Descricao.Caption = ""
        If TxtGrupo04 <> "" Then
            MsgBox "Grupo04 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo04 = ""
            TxtGrupo04.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela04_GotFocus()
    TxtTabela04.SelStart = 0
    TxtTabela04.SelLength = Len(TxtTabela04)
    TxtTabela04.BackColor = &H80000016
End Sub
Private Sub TxtTabela04_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela04_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela04_LostFocus()
    TxtTabela04.BackColor = &H80000005
End Sub
Private Sub TxtGrupo05_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo05.SelStart = 0
    TxtGrupo05.SelLength = Len(TxtGrupo05)
    TxtGrupo05.BackColor = &H80000016
End Sub
Private Sub TxtGrupo05_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo05 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo05
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo05_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo05_LostFocus()
    TxtGrupo05.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo05) <> 0 Then
        TxtGrupo05 = MFormat(TxtGrupo05, "######")
        DescricaoGrupo05
    Else
        LblGrupo05Descricao.Caption = ""
        TxtTabela05 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo05()
    If TxtGrupo05 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo05)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo05Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo05Descricao.Caption = ""
        If TxtGrupo05 <> "" Then
            MsgBox "Grupo05 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo05 = ""
            TxtGrupo05.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela05_GotFocus()
    TxtTabela05.SelStart = 0
    TxtTabela05.SelLength = Len(TxtTabela05)
    TxtTabela05.BackColor = &H80000016
End Sub
Private Sub TxtTabela05_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela05_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela05_LostFocus()
    TxtTabela05.BackColor = &H80000005
End Sub
Private Sub TxtGrupo06_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo06.SelStart = 0
    TxtGrupo06.SelLength = Len(TxtGrupo06)
    TxtGrupo06.BackColor = &H80000016
End Sub
Private Sub TxtGrupo06_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo06 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo06
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo06_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo06_LostFocus()
    TxtGrupo06.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo06) <> 0 Then
        TxtGrupo06 = MFormat(TxtGrupo06, "######")
        DescricaoGrupo06
    Else
        LblGrupo06Descricao.Caption = ""
        TxtTabela06 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo06()
    If TxtGrupo06 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo06)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo06Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo06Descricao.Caption = ""
        If TxtGrupo06 <> "" Then
            MsgBox "Grupo06 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo06 = ""
            TxtGrupo06.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela06_GotFocus()
    TxtTabela06.SelStart = 0
    TxtTabela06.SelLength = Len(TxtTabela06)
    TxtTabela06.BackColor = &H80000016
End Sub
Private Sub TxtTabela06_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela06_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela06_LostFocus()
    TxtTabela06.BackColor = &H80000005
End Sub
Private Sub TxtGrupo07_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo07.SelStart = 0
    TxtGrupo07.SelLength = Len(TxtGrupo07)
    TxtGrupo07.BackColor = &H80000016
End Sub
Private Sub TxtGrupo07_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo07 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo07
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo07_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo07_LostFocus()
    TxtGrupo07.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo07) <> 0 Then
        TxtGrupo07 = MFormat(TxtGrupo07, "######")
        DescricaoGrupo07
    Else
        LblGrupo07Descricao.Caption = ""
        TxtTabela07 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo07()
    If TxtGrupo07 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo07)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo07Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo07Descricao.Caption = ""
        If TxtGrupo07 <> "" Then
            MsgBox "Grupo07 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo07 = ""
            TxtGrupo07.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela07_GotFocus()
    TxtTabela07.SelStart = 0
    TxtTabela07.SelLength = Len(TxtTabela07)
    TxtTabela07.BackColor = &H80000016
End Sub
Private Sub TxtTabela07_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela07_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela07_LostFocus()
    TxtTabela07.BackColor = &H80000005
End Sub
Private Sub TxtGrupo08_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo08.SelStart = 0
    TxtGrupo08.SelLength = Len(TxtGrupo08)
    TxtGrupo08.BackColor = &H80000016
End Sub
Private Sub TxtGrupo08_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo08 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo08
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo08_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo08_LostFocus()
    TxtGrupo08.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo08) <> 0 Then
        TxtGrupo08 = MFormat(TxtGrupo08, "######")
        DescricaoGrupo08
    Else
        LblGrupo08Descricao.Caption = ""
        TxtTabela08 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo08()
    If TxtGrupo08 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo08)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo08Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo08Descricao.Caption = ""
        If TxtGrupo08 <> "" Then
            MsgBox "Grupo08 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo08 = ""
            TxtGrupo08.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela08_GotFocus()
    TxtTabela08.SelStart = 0
    TxtTabela08.SelLength = Len(TxtTabela08)
    TxtTabela08.BackColor = &H80000016
End Sub
Private Sub TxtTabela08_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela08_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela08_LostFocus()
    TxtTabela08.BackColor = &H80000005
End Sub
Private Sub TxtGrupo09_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo09.SelStart = 0
    TxtGrupo09.SelLength = Len(TxtGrupo09)
    TxtGrupo09.BackColor = &H80000016
End Sub
Private Sub TxtGrupo09_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo09 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo09
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo09_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo09_LostFocus()
    TxtGrupo09.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo09) <> 0 Then
        TxtGrupo09 = MFormat(TxtGrupo09, "######")
        DescricaoGrupo09
    Else
        LblGrupo09Descricao.Caption = ""
        TxtTabela09 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo09()
    If TxtGrupo09 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo09)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo09Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo09Descricao.Caption = ""
        If TxtGrupo09 <> "" Then
            MsgBox "Grupo09 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo09 = ""
            TxtGrupo09.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela09_GotFocus()
    TxtTabela09.SelStart = 0
    TxtTabela09.SelLength = Len(TxtTabela09)
    TxtTabela09.BackColor = &H80000016
End Sub
Private Sub TxtTabela09_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela09_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela09_LostFocus()
    TxtTabela09.BackColor = &H80000005
End Sub
Private Sub TxtGrupo10_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo10.SelStart = 0
    TxtGrupo10.SelLength = Len(TxtGrupo10)
    TxtGrupo10.BackColor = &H80000016
End Sub
Private Sub TxtGrupo10_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo10 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtGrupo10
        Transfer = UCase("Classificacao")
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo10_KeyPress(KeyAscii As Integer)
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
Private Sub TxtGrupo10_LostFocus()
    TxtGrupo10.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtGrupo10) <> 0 Then
        TxtGrupo10 = MFormat(TxtGrupo10, "######")
        DescricaoGrupo10
    Else
        LblGrupo10Descricao.Caption = ""
        TxtTabela10 = ""
        Classificar
    End If
End Sub
Private Sub DescricaoGrupo10()
    If TxtGrupo10 = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM ContPlano WHERE Classificacao = " + MSqlStr(TxtGrupo10)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupo10Descricao.Caption = TblCons("Descricao")
    Else
        LblGrupo10Descricao.Caption = ""
        If TxtGrupo10 <> "" Then
            MsgBox "Grupo10 Não Cadastrado", vbExclamation, "Atenção"
            TxtGrupo10 = ""
            TxtGrupo10.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTabela10_GotFocus()
    TxtTabela10.SelStart = 0
    TxtTabela10.SelLength = Len(TxtTabela10)
    TxtTabela10.BackColor = &H80000016
End Sub
Private Sub TxtTabela10_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTabela10_KeyPress(KeyAscii As Integer)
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
Private Sub TxtTabela10_LostFocus()
    TxtTabela10.BackColor = &H80000005
End Sub
Private Sub Classificar()
     Dim Grupo(10) As String
     Dim Descricao(10) As String
     Dim Tabela(10) As String
     For A = 1 To 10
         If A = 1 Then Grupo(A) = TxtGrupo01: Descricao(A) = LblGrupo01Descricao: Tabela(A) = TxtTabela01
         If A = 2 Then Grupo(A) = TxtGrupo02: Descricao(A) = LblGrupo02Descricao: Tabela(A) = TxtTabela02
         If A = 3 Then Grupo(A) = TxtGrupo03: Descricao(A) = LblGrupo03Descricao: Tabela(A) = TxtTabela03
         If A = 4 Then Grupo(A) = TxtGrupo04: Descricao(A) = LblGrupo04Descricao: Tabela(A) = TxtTabela04
         If A = 5 Then Grupo(A) = TxtGrupo05: Descricao(A) = LblGrupo05Descricao: Tabela(A) = TxtTabela05
         If A = 6 Then Grupo(A) = TxtGrupo06: Descricao(A) = LblGrupo06Descricao: Tabela(A) = TxtTabela06
         If A = 7 Then Grupo(A) = TxtGrupo07: Descricao(A) = LblGrupo07Descricao: Tabela(A) = TxtTabela07
         If A = 8 Then Grupo(A) = TxtGrupo08: Descricao(A) = LblGrupo08Descricao: Tabela(A) = TxtTabela08
         If A = 9 Then Grupo(A) = TxtGrupo09: Descricao(A) = LblGrupo09Descricao: Tabela(A) = TxtTabela09
         If A = 10 Then Grupo(A) = TxtGrupo10: Descricao(A) = LblGrupo10Descricao: Tabela(A) = TxtTabela10
         If Grupo(A) = "" Then Grupo(A) = "999999"
     Next A
     For A = 1 To 9
        For B = A + 1 To 10
            If Grupo(A) > Grupo(B) Then SWAP Grupo(A), Grupo(B): SWAP Descricao(A), Descricao(B): SWAP Tabela(A), Tabela(B)
        Next B
     Next A
     For A = 1 To 10
        If Grupo(A) = "999999" Then Grupo(A) = ""
         If A = 1 Then TxtGrupo01 = Grupo(A): LblGrupo01Descricao = Descricao(A): TxtTabela01 = Tabela(A)
         If A = 2 Then TxtGrupo02 = Grupo(A): LblGrupo02Descricao = Descricao(A): TxtTabela02 = Tabela(A)
         If A = 3 Then TxtGrupo03 = Grupo(A): LblGrupo03Descricao = Descricao(A): TxtTabela03 = Tabela(A)
         If A = 4 Then TxtGrupo04 = Grupo(A): LblGrupo04Descricao = Descricao(A): TxtTabela04 = Tabela(A)
         If A = 5 Then TxtGrupo05 = Grupo(A): LblGrupo05Descricao = Descricao(A): TxtTabela05 = Tabela(A)
         If A = 6 Then TxtGrupo06 = Grupo(A): LblGrupo06Descricao = Descricao(A): TxtTabela06 = Tabela(A)
         If A = 7 Then TxtGrupo07 = Grupo(A): LblGrupo07Descricao = Descricao(A): TxtTabela07 = Tabela(A)
         If A = 8 Then TxtGrupo08 = Grupo(A): LblGrupo08Descricao = Descricao(A): TxtTabela08 = Tabela(A)
         If A = 9 Then TxtGrupo09 = Grupo(A): LblGrupo09Descricao = Descricao(A): TxtTabela09 = Tabela(A)
         If A = 10 Then TxtGrupo10 = Grupo(A): LblGrupo10Descricao = Descricao(A): TxtTabela10 = Tabela(A)
     Next A
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
