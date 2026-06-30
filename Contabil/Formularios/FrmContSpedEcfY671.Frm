VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContSpedEcfY671 
   Caption         =   "Cadastro de Outras InFormações (Lucro Real) (Y671)"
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
   Icon            =   "FrmContSpedEcfY671.frx":0000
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
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtVl_Aliq_Red 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   26
         ToolTipText     =   "12-Alíquota Reduzida de que Trata a Lei no 11.774/2008"
         Top             =   2450
         Width           =   1140
      End
      Begin VB.TextBox TxtData 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10050
         MaxLength       =   10
         TabIndex        =   4
         Top             =   350
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3690
         MaxLength       =   2
         TabIndex        =   44
         Top             =   350
         Width           =   420
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1500
         MaxLength       =   10
         TabIndex        =   2
         Top             =   350
         Width           =   1200
      End
      Begin VB.TextBox TxtVl_Aq_Maq 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   6
         ToolTipText     =   "02-Aquisição de Máquinas, Aparelhos, Instrumentos e Equipamentos Novos "
         Top             =   700
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Doa_Crianca 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6000
         MaxLength       =   16
         TabIndex        =   8
         ToolTipText     =   "03-Doação aos Fundos dos Direitos da Criança e do Adolescente"
         Top             =   700
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Doa_Idoso 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   10
         ToolTipText     =   "04-Doação aos Fundos Nacional, Estaduais ou Municipais do Idoso  "
         Top             =   1050
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Aq_Imobilizado 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6000
         MaxLength       =   16
         TabIndex        =   12
         ToolTipText     =   "05-Aquisições para o Ativo Imobilizado "
         Top             =   1050
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Bx_Imobilizado 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   14
         ToolTipText     =   "06-Baixas do Ativo Imobilizado "
         Top             =   1400
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Inc_Ini 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6000
         MaxLength       =   16
         TabIndex        =   16
         ToolTipText     =   "07-Bens Sujeitos ao Incentivo de que Trata a Lei no 11.051/2004 no Início do Período "
         Top             =   1400
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Inc_Fin 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   18
         ToolTipText     =   "08-Bens Sujeitos ao Incentivo de que Trata a Lei no 11.051/2004 no Fim do Período"
         Top             =   1750
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Csll_DepRec_Ini 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6000
         MaxLength       =   16
         TabIndex        =   20
         ToolTipText     =   "09-Saldo de Créditos de CSLL sobre Depreciação no Início do Período"
         Top             =   1750
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Oc_Sem_Iof 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1500
         MaxLength       =   16
         TabIndex        =   22
         ToolTipText     =   "10-Valor das Operações de Câmbio com Isenção de IOF"
         Top             =   2100
         Width           =   1920
      End
      Begin VB.TextBox TxtVl_Folha_Aliq_Red 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6000
         MaxLength       =   16
         TabIndex        =   24
         ToolTipText     =   "11-Valor Total da Folha Sujeita à Alíquota Reduzida de que Trata a Lei nº 11.774/2008"
         Top             =   2100
         Width           =   1920
      End
      Begin VB.TextBox TxtInd_Alter_Capital 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1500
         MaxLength       =   1
         TabIndex        =   28
         ToolTipText     =   "13-Alteração de Capital na Forma dos art. 22 e 23 da Lei no 9.249/1995-0-Não preenchido   1-Não   2-Sim "
         Top             =   2800
         Width           =   250
      End
      Begin VB.TextBox TxtInd_Bcn_Csll 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6000
         MaxLength       =   1
         TabIndex        =   30
         ToolTipText     =   "14-Opção pela Escrituração, no Ativo, da Base de Cálculo Negativa da CSLL (MP no 1.807/1999, art. 8º)-0-Não preenchido   1-Não   "
         Top             =   2800
         Width           =   250
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   31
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
         TabIndex        =   32
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY671.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   33
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY671.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   34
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
         TabIndex        =   35
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY671.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   36
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContSpedEcfY671.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   37
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContSpedEcfY671.frx":2612
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   38
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   39
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10830
         Top             =   5490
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
         Left            =   210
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
               Picture         =   "FrmContSpedEcfY671.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContSpedEcfY671.frx":4CBC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   41
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmContSpedEcfY671.frx":4FD6
      End
      Begin VB.Label LblVl_Aliq_Red 
         AutoSize        =   -1  'True
         Caption         =   "Vl_Aliq_Red :"
         Height          =   210
         Left            =   150
         TabIndex        =   25
         Top             =   2450
         Width           =   975
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Data :"
         Height          =   210
         Left            =   9480
         TabIndex        =   3
         Top             =   350
         Width           =   420
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4200
         TabIndex        =   45
         Top             =   350
         Width           =   4875
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   3000
         TabIndex        =   43
         Top             =   350
         Width           =   720
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   150
         TabIndex        =   1
         Top             =   350
         Width           =   690
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1515
         Left            =   9270
         Picture         =   "FrmContSpedEcfY671.frx":58B0
         Stretch         =   -1  'True
         Top             =   1035
         Width           =   1665
      End
      Begin VB.Label LblVl_Aq_Maq 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Aq_Maq :"
         Height          =   210
         Left            =   150
         TabIndex        =   5
         Top             =   700
         Width           =   930
      End
      Begin VB.Label LblVl_Doa_Crianca 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Doa_Crianca :"
         Height          =   210
         Left            =   4200
         TabIndex        =   7
         Top             =   700
         Width           =   1260
      End
      Begin VB.Label LblVl_Doa_Idoso 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Doa_Idoso :"
         Height          =   210
         Left            =   150
         TabIndex        =   9
         Top             =   1050
         Width           =   1095
      End
      Begin VB.Label LblVl_Aq_Imobilizado 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Aq_Imobilizado :"
         Height          =   210
         Left            =   4200
         TabIndex        =   11
         Top             =   1050
         Width           =   1410
      End
      Begin VB.Label LblVl_Bx_Imobilizado 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Bx_Imobilizado :"
         Height          =   210
         Left            =   150
         TabIndex        =   13
         Top             =   1400
         Width           =   1395
      End
      Begin VB.Label LblVl_Inc_Ini 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Inc_Ini :"
         Height          =   210
         Left            =   4200
         TabIndex        =   15
         Top             =   1400
         Width           =   780
      End
      Begin VB.Label LblVl_Inc_Fin 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Inc_Fin :"
         Height          =   210
         Left            =   150
         TabIndex        =   17
         Top             =   1750
         Width           =   840
      End
      Begin VB.Label LblVl_Csll_DepRec_Ini 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Csll_DepRec_Ini :"
         Height          =   210
         Left            =   4200
         TabIndex        =   19
         Top             =   1750
         Width           =   1485
      End
      Begin VB.Label LblVl_Oc_Sem_Iof 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Oc_Sem_Iof :"
         Height          =   210
         Left            =   150
         TabIndex        =   21
         Top             =   2100
         Width           =   1215
      End
      Begin VB.Label LblVl_Folha_Aliq_Red 
         AutoSize        =   -1  'True
         Caption         =   "&Vl_Folha_Aliq_Red :"
         Height          =   210
         Left            =   4200
         TabIndex        =   23
         Top             =   2100
         Width           =   1455
      End
      Begin VB.Label LblInd_Alter_Capital 
         AutoSize        =   -1  'True
         Caption         =   "&Ind_Alter_Capital :"
         Height          =   210
         Left            =   150
         TabIndex        =   27
         Top             =   2800
         Width           =   1305
      End
      Begin VB.Label LblInd_Bcn_Csll 
         AutoSize        =   -1  'True
         Caption         =   "&Ind_Bcn_Csll :"
         Height          =   210
         Left            =   4200
         TabIndex        =   29
         Top             =   2800
         Width           =   1020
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
         TabIndex        =   42
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   40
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
Attribute VB_Name = "FrmContSpedEcfY671"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblContSpedEcfY671 As Recordset
Dim TblContSpedEcfY671Aux As Recordset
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
    TxtData.Enabled = True
    TxtVl_Aq_Maq.Enabled = True
    TxtVl_Doa_Crianca.Enabled = True
    TxtVl_Doa_Idoso.Enabled = True
    TxtVl_Aq_Imobilizado.Enabled = True
    TxtVl_Bx_Imobilizado.Enabled = True
    TxtVl_Inc_Ini.Enabled = True
    TxtVl_Inc_Fin.Enabled = True
    TxtVl_Csll_DepRec_Ini.Enabled = True
    TxtVl_Oc_Sem_Iof.Enabled = True
    TxtVl_Folha_Aliq_Red.Enabled = True
    TxtVl_Aliq_Red.Enabled = True
    TxtInd_Alter_Capital.Enabled = True
    TxtInd_Bcn_Csll.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtData.Enabled = False
    TxtVl_Aq_Maq.Enabled = False
    TxtVl_Doa_Crianca.Enabled = False
    TxtVl_Doa_Idoso.Enabled = False
    TxtVl_Aq_Imobilizado.Enabled = False
    TxtVl_Bx_Imobilizado.Enabled = False
    TxtVl_Inc_Ini.Enabled = False
    TxtVl_Inc_Fin.Enabled = False
    TxtVl_Csll_DepRec_Ini.Enabled = False
    TxtVl_Oc_Sem_Iof.Enabled = False
    TxtVl_Folha_Aliq_Red.Enabled = False
    TxtVl_Aliq_Red.Enabled = False
    TxtInd_Alter_Capital.Enabled = False
    TxtInd_Bcn_Csll.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblContSpedEcfY671.EOF Or TblContSpedEcfY671.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM ContSpedEcfY671 WHERE Registro = " + MSqlStr(TblContSpedEcfY671("Registro"))
    Set TblContSpedEcfY671Aux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContSpedEcfY671Aux("Registro"))) Then TxtRegistro = Trim(TblContSpedEcfY671Aux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblContSpedEcfY671Aux("Empresa"))) Then TxtEmpresa = Trim(TblContSpedEcfY671Aux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblContSpedEcfY671Aux("Data"))) Then TxtData = Trim(TblContSpedEcfY671Aux("Data")) Else TxtData = ""
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Aq_Maq"))) Then TxtVl_Aq_Maq = MFormat(TblContSpedEcfY671Aux("Vl_Aq_Maq"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Doa_Crianca"))) Then TxtVl_Doa_Crianca = MFormat(TblContSpedEcfY671Aux("Vl_Doa_Crianca"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Doa_Idoso"))) Then TxtVl_Doa_Idoso = MFormat(TblContSpedEcfY671Aux("Vl_Doa_Idoso"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Aq_Imobilizado"))) Then TxtVl_Aq_Imobilizado = MFormat(TblContSpedEcfY671Aux("Vl_Aq_Imobilizado"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Bx_Imobilizado"))) Then TxtVl_Bx_Imobilizado = MFormat(TblContSpedEcfY671Aux("Vl_Bx_Imobilizado"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Inc_Ini"))) Then TxtVl_Inc_Ini = MFormat(TblContSpedEcfY671Aux("Vl_Inc_Ini"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Inc_Fin"))) Then TxtVl_Inc_Fin = MFormat(TblContSpedEcfY671Aux("Vl_Inc_Fin"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Csll_DepRec_Ini"))) Then TxtVl_Csll_DepRec_Ini = MFormat(TblContSpedEcfY671Aux("Vl_Csll_DepRec_Ini"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Oc_Sem_Iof"))) Then TxtVl_Oc_Sem_Iof = MFormat(TblContSpedEcfY671Aux("Vl_Oc_Sem_Iof"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Folha_Aliq_Red"))) Then TxtVl_Folha_Aliq_Red = MFormat(TblContSpedEcfY671Aux("Vl_Folha_Aliq_Red"), "999999999999#,##")
    If Not (IsNull(TblContSpedEcfY671Aux("Vl_Aliq_Red"))) Then TxtVl_Aliq_Red = MFormat(TblContSpedEcfY671Aux("Vl_Aliq_Red"), "999#,####")
    If Not (IsNull(TblContSpedEcfY671Aux("Ind_Alter_Capital"))) Then TxtInd_Alter_Capital = Trim(TblContSpedEcfY671Aux("Ind_Alter_Capital")) Else TxtInd_Alter_Capital = ""
    If Not (IsNull(TblContSpedEcfY671Aux("Ind_Bcn_Csll"))) Then TxtInd_Bcn_Csll = Trim(TblContSpedEcfY671Aux("Ind_Bcn_Csll")) Else TxtInd_Bcn_Csll = ""
    DescricaoEmpresa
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Aq_Maq": CpoTxt(NCpo) = TxtVl_Aq_Maq: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Doa_Crianca": CpoTxt(NCpo) = TxtVl_Doa_Crianca: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Doa_Idoso": CpoTxt(NCpo) = TxtVl_Doa_Idoso: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Aq_Imobilizado": CpoTxt(NCpo) = TxtVl_Aq_Imobilizado: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Bx_Imobilizado": CpoTxt(NCpo) = TxtVl_Bx_Imobilizado: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Inc_Ini": CpoTxt(NCpo) = TxtVl_Inc_Ini: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Inc_Fin": CpoTxt(NCpo) = TxtVl_Inc_Fin: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Csll_DepRec_Ini": CpoTxt(NCpo) = TxtVl_Csll_DepRec_Ini: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Oc_Sem_Iof": CpoTxt(NCpo) = TxtVl_Oc_Sem_Iof: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Folha_Aliq_Red": CpoTxt(NCpo) = TxtVl_Folha_Aliq_Red: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Vl_Aliq_Red": CpoTxt(NCpo) = TxtVl_Aliq_Red: CpoMas(NCpo) = "999#.####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ind_Alter_Capital": CpoTxt(NCpo) = TxtInd_Alter_Capital: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ind_Bcn_Csll": CpoTxt(NCpo) = TxtInd_Bcn_Csll: CpoMas(NCpo) = "A1"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE ContSpedEcfY671 WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO ContSpedEcfY671(" + Chr(13)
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
        SQL = "UPDATE ContSpedEcfY671 SET " + Chr(13)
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
    TxtVl_Aq_Maq = ""
    TxtVl_Doa_Crianca = ""
    TxtVl_Doa_Idoso = ""
    TxtVl_Aq_Imobilizado = ""
    TxtVl_Bx_Imobilizado = ""
    TxtVl_Inc_Ini = ""
    TxtVl_Inc_Fin = ""
    TxtVl_Csll_DepRec_Ini = ""
    TxtVl_Oc_Sem_Iof = ""
    TxtVl_Folha_Aliq_Red = ""
    TxtVl_Aliq_Red = ""
    TxtInd_Alter_Capital = ""
    TxtInd_Bcn_Csll = ""
    LblEmpresaDescricao.Caption = ""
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
        'If TxtVl_Aq_Maq  = "" Then TxtVl_Aq_Maq.SetFocus : Exit Sub
        'If TxtVl_Doa_Crianca  = "" Then TxtVl_Doa_Crianca.SetFocus : Exit Sub
        'If TxtVl_Doa_Idoso  = "" Then TxtVl_Doa_Idoso.SetFocus : Exit Sub
        'If TxtVl_Aq_Imobilizado  = "" Then TxtVl_Aq_Imobilizado.SetFocus : Exit Sub
        'If TxtVl_Bx_Imobilizado  = "" Then TxtVl_Bx_Imobilizado.SetFocus : Exit Sub
        'If TxtVl_Inc_Ini  = "" Then TxtVl_Inc_Ini.SetFocus : Exit Sub
        'If TxtVl_Inc_Fin  = "" Then TxtVl_Inc_Fin.SetFocus : Exit Sub
        'If TxtVl_Csll_DepRec_Ini  = "" Then TxtVl_Csll_DepRec_Ini.SetFocus : Exit Sub
        'If TxtVl_Oc_Sem_Iof  = "" Then TxtVl_Oc_Sem_Iof.SetFocus : Exit Sub
        'If TxtVl_Folha_Aliq_Red  = "" Then TxtVl_Folha_Aliq_Red.SetFocus : Exit Sub
        'If TxtVl_Aliq_Red  = "" Then TxtVl_Aliq_Red.SetFocus : Exit Sub
        'If TxtInd_Alter_Capital  = "" Then TxtInd_Alter_Capital.SetFocus : Exit Sub
        'If TxtInd_Bcn_Csll  = "" Then TxtInd_Bcn_Csll.SetFocus : Exit Sub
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
        Imprimir.ReportFileName = CaminhoRelatorio + "ContSpedEcfY671.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de ContSpedEcfY671"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContSpedEcfY671.Show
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
            SQL = "SELECT Registro FROM ContSpedEcfY671 WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblContSpedEcfY671 = AbreTabela.SqlSELECT(SQL)
            If Not (TblContSpedEcfY671.EOF) Then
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
    TblContSpedEcfY671.MoveFirst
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
    If TblContSpedEcfY671.BOF Then Exit Sub
    TblContSpedEcfY671.MovePrevious
    If TblContSpedEcfY671.BOF Then Exit Sub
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
    If TblContSpedEcfY671.EOF Then Exit Sub
    TblContSpedEcfY671.MoveNext
    If TblContSpedEcfY671.EOF Then Exit Sub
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
    TblContSpedEcfY671.MoveLast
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
    Navega.SelStart = TblContSpedEcfY671.AbsolutePosition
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
    TblContSpedEcfY671.MoveFirst
    TblContSpedEcfY671.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM ContSpedEcfY671"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContSpedEcfY671"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblContSpedEcfY671 = AbreTabela.SqlSELECT(SQL)
    TblContSpedEcfY671.MoveFirst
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
    SQL = "SELECT Count(*) FROM ContSpedEcfY671"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM ContSpedEcfY671"
    SQ = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblContSpedEcfY671 = AbreTabela.SqlSELECT(SQL)
    TblContSpedEcfY671.MoveFirst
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
Private Sub TxtRegistro_DblClick()
    If Opcao = "E" Or Opcao = "A" Or Opcao = "V" Then
        SQL = " SELECT MAX(Registro)" + Chr(13)
        SQL = SQL + "  FROM ContSpedEcfY671" + Chr(13)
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
            TxtRegistro = MFormat(MVal(PSqlMaxReg("ContSpedEcfY671", "Registro", TblWorkEmp("Empresa")) + 1), "##########")
            'TxtRegistro = PSqlRegSeq("ContSpedEcfY671",TblWorkEmp("Empresa"), True)
            'TxtRegistro = PSqlCodDisp("ContSpedEcfY671",10,TblWorkEmp("Empresa"))
            'TxtRegistro = PSqlCodDispPadrao("ContSpedEcfY671",10,TblWorkEmp("Empresa"))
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
        FrmGridContSpedEcfY671.Show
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
    TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(TxtRegistro, "##########"), 3)
    If TxtEmpresa = "" Then TxtEmpresa = TblWorkEmp("Empresa"): DescricaoEmpresa
    If TxtData = "" Then TxtData = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    DispLblNavegacao
    SQL = "SELECT Registro FROM ContSpedEcfY671 WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblContSpedEcfY671 = AbreTabela.SqlSELECT(SQL)
    If Not (TblContSpedEcfY671.EOF) Then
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
Private Sub TxtVl_Aq_Maq_GotFocus()
    TxtVl_Aq_Maq.SelStart = 0
    TxtVl_Aq_Maq.SelLength = Len(TxtVl_Aq_Maq)
    TxtVl_Aq_Maq.BackColor = &H80000016
End Sub
Private Sub TxtVl_Aq_Maq_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Aq_Maq_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Aq_Maq_LostFocus()
    TxtVl_Aq_Maq.BackColor = &H80000005
    If Len(TxtVl_Aq_Maq) <> 0 Then
        TxtVl_Aq_Maq = MFormat(TxtVl_Aq_Maq, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Doa_Crianca_GotFocus()
    TxtVl_Doa_Crianca.SelStart = 0
    TxtVl_Doa_Crianca.SelLength = Len(TxtVl_Doa_Crianca)
    TxtVl_Doa_Crianca.BackColor = &H80000016
End Sub
Private Sub TxtVl_Doa_Crianca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Doa_Crianca_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Doa_Crianca_LostFocus()
    TxtVl_Doa_Crianca.BackColor = &H80000005
    If Len(TxtVl_Doa_Crianca) <> 0 Then
        TxtVl_Doa_Crianca = MFormat(TxtVl_Doa_Crianca, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Doa_Idoso_GotFocus()
    TxtVl_Doa_Idoso.SelStart = 0
    TxtVl_Doa_Idoso.SelLength = Len(TxtVl_Doa_Idoso)
    TxtVl_Doa_Idoso.BackColor = &H80000016
End Sub
Private Sub TxtVl_Doa_Idoso_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Doa_Idoso_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Doa_Idoso_LostFocus()
    TxtVl_Doa_Idoso.BackColor = &H80000005
    If Len(TxtVl_Doa_Idoso) <> 0 Then
        TxtVl_Doa_Idoso = MFormat(TxtVl_Doa_Idoso, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Aq_Imobilizado_GotFocus()
    TxtVl_Aq_Imobilizado.SelStart = 0
    TxtVl_Aq_Imobilizado.SelLength = Len(TxtVl_Aq_Imobilizado)
    TxtVl_Aq_Imobilizado.BackColor = &H80000016
End Sub
Private Sub TxtVl_Aq_Imobilizado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Aq_Imobilizado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Aq_Imobilizado_LostFocus()
    TxtVl_Aq_Imobilizado.BackColor = &H80000005
    If Len(TxtVl_Aq_Imobilizado) <> 0 Then
        TxtVl_Aq_Imobilizado = MFormat(TxtVl_Aq_Imobilizado, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Bx_Imobilizado_GotFocus()
    TxtVl_Bx_Imobilizado.SelStart = 0
    TxtVl_Bx_Imobilizado.SelLength = Len(TxtVl_Bx_Imobilizado)
    TxtVl_Bx_Imobilizado.BackColor = &H80000016
End Sub
Private Sub TxtVl_Bx_Imobilizado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Bx_Imobilizado_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Bx_Imobilizado_LostFocus()
    TxtVl_Bx_Imobilizado.BackColor = &H80000005
    If Len(TxtVl_Bx_Imobilizado) <> 0 Then
        TxtVl_Bx_Imobilizado = MFormat(TxtVl_Bx_Imobilizado, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Inc_Ini_GotFocus()
    TxtVl_Inc_Ini.SelStart = 0
    TxtVl_Inc_Ini.SelLength = Len(TxtVl_Inc_Ini)
    TxtVl_Inc_Ini.BackColor = &H80000016
End Sub
Private Sub TxtVl_Inc_Ini_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Inc_Ini_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Inc_Ini_LostFocus()
    TxtVl_Inc_Ini.BackColor = &H80000005
    If Len(TxtVl_Inc_Ini) <> 0 Then
        TxtVl_Inc_Ini = MFormat(TxtVl_Inc_Ini, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Inc_Fin_GotFocus()
    TxtVl_Inc_Fin.SelStart = 0
    TxtVl_Inc_Fin.SelLength = Len(TxtVl_Inc_Fin)
    TxtVl_Inc_Fin.BackColor = &H80000016
End Sub
Private Sub TxtVl_Inc_Fin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Inc_Fin_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Inc_Fin_LostFocus()
    TxtVl_Inc_Fin.BackColor = &H80000005
    If Len(TxtVl_Inc_Fin) <> 0 Then
        TxtVl_Inc_Fin = MFormat(TxtVl_Inc_Fin, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Csll_DepRec_Ini_GotFocus()
    TxtVl_Csll_DepRec_Ini.SelStart = 0
    TxtVl_Csll_DepRec_Ini.SelLength = Len(TxtVl_Csll_DepRec_Ini)
    TxtVl_Csll_DepRec_Ini.BackColor = &H80000016
End Sub
Private Sub TxtVl_Csll_DepRec_Ini_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Csll_DepRec_Ini_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Csll_DepRec_Ini_LostFocus()
    TxtVl_Csll_DepRec_Ini.BackColor = &H80000005
    If Len(TxtVl_Csll_DepRec_Ini) <> 0 Then
        TxtVl_Csll_DepRec_Ini = MFormat(TxtVl_Csll_DepRec_Ini, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Oc_Sem_Iof_GotFocus()
    TxtVl_Oc_Sem_Iof.SelStart = 0
    TxtVl_Oc_Sem_Iof.SelLength = Len(TxtVl_Oc_Sem_Iof)
    TxtVl_Oc_Sem_Iof.BackColor = &H80000016
End Sub
Private Sub TxtVl_Oc_Sem_Iof_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Oc_Sem_Iof_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Oc_Sem_Iof_LostFocus()
    TxtVl_Oc_Sem_Iof.BackColor = &H80000005
    If Len(TxtVl_Oc_Sem_Iof) <> 0 Then
        TxtVl_Oc_Sem_Iof = MFormat(TxtVl_Oc_Sem_Iof, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Folha_Aliq_Red_GotFocus()
    TxtVl_Folha_Aliq_Red.SelStart = 0
    TxtVl_Folha_Aliq_Red.SelLength = Len(TxtVl_Folha_Aliq_Red)
    TxtVl_Folha_Aliq_Red.BackColor = &H80000016
End Sub
Private Sub TxtVl_Folha_Aliq_Red_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Folha_Aliq_Red_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Folha_Aliq_Red_LostFocus()
    TxtVl_Folha_Aliq_Red.BackColor = &H80000005
    If Len(TxtVl_Folha_Aliq_Red) <> 0 Then
        TxtVl_Folha_Aliq_Red = MFormat(TxtVl_Folha_Aliq_Red, "999999999999#,##")
    End If
End Sub
Private Sub TxtVl_Aliq_Red_GotFocus()
    TxtVl_Aliq_Red.SelStart = 0
    TxtVl_Aliq_Red.SelLength = Len(TxtVl_Aliq_Red)
    TxtVl_Aliq_Red.BackColor = &H80000016
End Sub
Private Sub TxtVl_Aliq_Red_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtVl_Aliq_Red_KeyPress(KeyAscii As Integer)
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
Private Sub TxtVl_Aliq_Red_LostFocus()
    TxtVl_Aliq_Red.BackColor = &H80000005
    If Len(TxtVl_Aliq_Red) <> 0 Then
        TxtVl_Aliq_Red = MFormat(TxtVl_Aliq_Red, "999#,####")
    End If
End Sub
Private Sub TxtInd_Alter_Capital_GotFocus()
    TxtInd_Alter_Capital.SelStart = 0
    TxtInd_Alter_Capital.SelLength = Len(TxtInd_Alter_Capital)
    TxtInd_Alter_Capital.BackColor = &H80000016
End Sub
Private Sub TxtInd_Alter_Capital_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInd_Alter_Capital_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("2") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInd_Alter_Capital_LostFocus()
    TxtInd_Alter_Capital.BackColor = &H80000005
End Sub
Private Sub TxtInd_Bcn_Csll_GotFocus()
    TxtInd_Bcn_Csll.SelStart = 0
    TxtInd_Bcn_Csll.SelLength = Len(TxtInd_Bcn_Csll)
    TxtInd_Bcn_Csll.BackColor = &H80000016
End Sub
Private Sub TxtInd_Bcn_Csll_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInd_Bcn_Csll_KeyPress(KeyAscii As Integer)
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
    If KeyAscii < Asc("0") Or KeyAscii > Asc("1") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInd_Bcn_Csll_LostFocus()
    TxtInd_Bcn_Csll.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
