VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmLivFecp 
   Caption         =   "Lançamento do FECP (Fundo de Erradicação e Combate a Pobreza)"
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
   Icon            =   "FrmLivFecp.frx":0000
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
      Begin VB.CommandButton CmdCalc 
         Caption         =   "Buscar valores do mês"
         Height          =   1095
         Index           =   2
         Left            =   3780
         Picture         =   "FrmLivFecp.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   41
         ToolTipText     =   "Buscar valores do mês"
         Top             =   3320
         Visible         =   0   'False
         Width           =   1875
      End
      Begin VB.TextBox TxtFecpSaidas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3690
         MaxLength       =   16
         TabIndex        =   13
         Top             =   2870
         Width           =   1920
      End
      Begin VB.TextBox TxtFecpEntradas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3690
         MaxLength       =   16
         TabIndex        =   8
         Top             =   2510
         Width           =   1920
      End
      Begin VB.TextBox TxtIncidenteSaida 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8450
         MaxLength       =   1
         TabIndex        =   15
         Top             =   2870
         Visible         =   0   'False
         Width           =   270
      End
      Begin VB.TextBox TxtIncidenteEntrada 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8450
         MaxLength       =   1
         TabIndex        =   10
         Top             =   2510
         Visible         =   0   'False
         Width           =   270
      End
      Begin VB.CommandButton CmdCalc 
         Height          =   285
         Index           =   1
         Left            =   3350
         Picture         =   "FrmLivFecp.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   40
         ToolTipText     =   "Buscar valores de Saídas do mês"
         Top             =   2870
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CommandButton CmdCalc 
         Height          =   285
         Index           =   0
         Left            =   3350
         Picture         =   "FrmLivFecp.frx":171E
         Style           =   1  'Graphical
         TabIndex        =   39
         ToolTipText     =   "Buscar valores de Entradas do mês"
         Top             =   2510
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox TxtRegistro 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1380
         MaxLength       =   10
         TabIndex        =   2
         Top             =   870
         Width           =   1200
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4500
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   35
         Top             =   870
         Width           =   420
      End
      Begin VB.TextBox TxtMesAno 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1380
         Locked          =   -1  'True
         MaxLength       =   4
         TabIndex        =   38
         Top             =   1380
         Width           =   800
      End
      Begin VB.TextBox TxtCodApuracao 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1380
         MaxLength       =   8
         TabIndex        =   4
         Top             =   1950
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.TextBox TxtEntradas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1380
         MaxLength       =   16
         TabIndex        =   7
         Top             =   2510
         Width           =   1920
      End
      Begin VB.TextBox TxtSaidas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1380
         MaxLength       =   16
         TabIndex        =   12
         Top             =   2870
         Width           =   1920
      End
      Begin VB.TextBox TxtBaseCalculo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1380
         Locked          =   -1  'True
         MaxLength       =   16
         TabIndex        =   17
         Top             =   3230
         Width           =   1920
      End
      Begin VB.TextBox TxtAliquota 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1380
         MaxLength       =   11
         TabIndex        =   19
         Top             =   3590
         Visible         =   0   'False
         Width           =   1320
      End
      Begin VB.TextBox TxtValorImposto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1380
         Locked          =   -1  'True
         MaxLength       =   16
         TabIndex        =   21
         Top             =   3950
         Width           =   1920
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   22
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
         TabIndex        =   23
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivFecp.frx":1CA8
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   24
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivFecp.frx":23FA
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   25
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
         TabIndex        =   26
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivFecp.frx":2B4C
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   27
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivFecp.frx":329E
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   28
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivFecp.frx":39F0
      End
      Begin VB.OptionButton OptRegistro 
         Caption         =   "Registro"
         Height          =   315
         Left            =   5535
         TabIndex        =   29
         Top             =   5220
         Width           =   1000
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   30
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10890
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
         Left            =   30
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
               Picture         =   "FrmLivFecp.frx":3F8A
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":42A6
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":45C2
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":48DE
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":51BA
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":54D6
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":592A
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":5D7E
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivFecp.frx":609A
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   32
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmLivFecp.frx":63B4
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "Imposto"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   165
         Left            =   3690
         TabIndex        =   43
         Top             =   2330
         Width           =   1920
      End
      Begin VB.Label LblTitEntradas 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "Base Total"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   165
         Left            =   1380
         TabIndex        =   42
         Top             =   2330
         Width           =   1920
      End
      Begin VB.Label LblIncidenteSaida 
         AutoSize        =   -1  'True
         Caption         =   "Somente Incidente de Saídas :"
         Height          =   210
         Left            =   5960
         TabIndex        =   14
         Top             =   2870
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label LblIncidenteEntrada 
         AutoSize        =   -1  'True
         Caption         =   "Somente Incidente de Entradas :"
         Height          =   210
         Left            =   5960
         TabIndex        =   9
         Top             =   2510
         Visible         =   0   'False
         Width           =   2325
      End
      Begin VB.Label LblRegistro 
         AutoSize        =   -1  'True
         Caption         =   "&Registro :"
         Height          =   210
         Left            =   210
         TabIndex        =   1
         Top             =   870
         Width           =   690
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   3330
         TabIndex        =   34
         Top             =   870
         Width           =   720
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4965
         TabIndex        =   36
         Top             =   870
         Width           =   4065
      End
      Begin VB.Label LblMesAno 
         AutoSize        =   -1  'True
         Caption         =   "&Mês Ano :"
         Height          =   210
         Left            =   210
         TabIndex        =   37
         Top             =   1380
         Width           =   735
      End
      Begin VB.Label LblCodApuracao 
         AutoSize        =   -1  'True
         Caption         =   "&Cod.Apuração :"
         Height          =   210
         Left            =   210
         TabIndex        =   3
         Top             =   1950
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Label LblCodApuracaoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2400
         TabIndex        =   5
         Top             =   1950
         Visible         =   0   'False
         Width           =   5895
      End
      Begin VB.Label LblEntradas 
         AutoSize        =   -1  'True
         Caption         =   "&Entradas :"
         Height          =   210
         Left            =   210
         TabIndex        =   6
         Top             =   2510
         Width           =   735
      End
      Begin VB.Label LblSaidas 
         AutoSize        =   -1  'True
         Caption         =   "&Saidas :"
         Height          =   210
         Left            =   210
         TabIndex        =   11
         Top             =   2870
         Width           =   585
      End
      Begin VB.Label LblBaseCalculo 
         AutoSize        =   -1  'True
         Caption         =   "&Base Calculo :"
         Height          =   210
         Left            =   210
         TabIndex        =   16
         Top             =   3230
         Width           =   1035
      End
      Begin VB.Label LblAliquota 
         AutoSize        =   -1  'True
         Caption         =   "&Aliquota :"
         Height          =   210
         Left            =   210
         TabIndex        =   18
         Top             =   3590
         Visible         =   0   'False
         Width           =   675
      End
      Begin VB.Label LblValorImposto 
         AutoSize        =   -1  'True
         Caption         =   "&Valor Imposto :"
         Height          =   210
         Left            =   210
         TabIndex        =   20
         Top             =   3950
         Width           =   1080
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
         TabIndex        =   33
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   31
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
Attribute VB_Name = "FrmLivFecp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer

Dim Opcao As String
Dim TblLivFecp As Recordset
Dim TblLivFecpAux As Recordset
Dim Registro As String
Dim CodApuracao As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCodApuracao WHERE Codigo = " + MSqlStr("00000000")
    Set TblLivApur = AbreTabela.SqlSELECT(SQL)
    If TblLivApur.EOF Then
        SQL = "INSERT INTO LivCodApuracao (Codigo,Nome) VALUES ('00000000','NÃO CADASTRADO')"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblLivApur = Nothing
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
    TxtMesAno.Enabled = True
    TxtIncidenteEntrada.Enabled = True
    TxtIncidenteSaida.Enabled = True
    TxtCodApuracao.Enabled = True
    TxtEntradas.Enabled = True
    TxtFecpEntradas.Enabled = True
    TxtSaidas.Enabled = True
    TxtFecpSaidas.Enabled = True
    TxtBaseCalculo.Enabled = True
    TxtAliquota.Enabled = True
    TxtValorImposto.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRegistro.Enabled = False
    TxtEmpresa.Enabled = False
    TxtMesAno.Enabled = False
    TxtIncidenteEntrada.Enabled = False
    TxtIncidenteSaida.Enabled = False
    TxtCodApuracao.Enabled = False
    TxtEntradas.Enabled = False
    TxtFecpEntradas.Enabled = False
    TxtSaidas.Enabled = False
    TxtFecpSaidas.Enabled = False
    TxtBaseCalculo.Enabled = False
    TxtAliquota.Enabled = False
    TxtValorImposto.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblLivFecp.EOF Or TblLivFecp.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM LivFecp WHERE Registro = " + MSqlStr(TblLivFecp("Registro"))
    Set TblLivFecpAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblLivFecpAux("Registro"))) Then TxtRegistro = Trim(TblLivFecpAux("Registro")) Else TxtRegistro = ""
    If Not (IsNull(TblLivFecpAux("Empresa"))) Then TxtEmpresa = Trim(TblLivFecpAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblLivFecpAux("MesAno"))) Then TxtMesAno = Trim(TblLivFecpAux("MesAno")) Else TxtMesAno = ""
    If Not (IsNull(TblLivFecpAux("IncidenteEntrada"))) Then TxtIncidenteEntrada = Trim(TblLivFecpAux("IncidenteEntrada")) Else TxtIncidenteEntrada = ""
    If Not (IsNull(TblLivFecpAux("IncidenteSaida"))) Then TxtIncidenteSaida = Trim(TblLivFecpAux("IncidenteSaida")) Else TxtIncidenteSaida = ""
    If Not (IsNull(TblLivFecpAux("CodApuracao"))) Then TxtCodApuracao = Trim(TblLivFecpAux("CodApuracao")) Else TxtCodApuracao = ""
    If Not (IsNull(TblLivFecpAux("Entradas"))) Then TxtEntradas = MFormat(TblLivFecpAux("Entradas"), "999999999999#,##")
    If Not (IsNull(TblLivFecpAux("FecpEntradas"))) Then TxtFecpEntradas = MFormat(TblLivFecpAux("FecpEntradas"), "999999999999#,##")
    If Not (IsNull(TblLivFecpAux("Saidas"))) Then TxtSaidas = MFormat(TblLivFecpAux("Saidas"), "999999999999#,##")
    If Not (IsNull(TblLivFecpAux("FecpSaidas"))) Then TxtFecpSaidas = MFormat(TblLivFecpAux("FecpSaidas"), "999999999999#,##")
    If Not (IsNull(TblLivFecpAux("BaseCalculo"))) Then TxtBaseCalculo = MFormat(TblLivFecpAux("BaseCalculo"), "999999999999#,##")
    If Not (IsNull(TblLivFecpAux("Aliquota"))) Then TxtAliquota = MFormat(TblLivFecpAux("Aliquota"), "999999#,###")
    If Not (IsNull(TblLivFecpAux("ValorImposto"))) Then TxtValorImposto = MFormat(TblLivFecpAux("ValorImposto"), "999999999999#,##")
    DescricaoEmpresa
    DescricaoCodApuracao
    Registro = TxtRegistro
    DispLblNavegacao
    CodApuracao = TxtCodApuracao
End Sub
Private Sub DispLblNavegacao()
    If TxtRegistro <> "" Then
        LblNavegacao = TxtRegistro + " " + TxtMesAno
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdCalc_Click(Index As Integer)
    Screen.MousePointer = vbHourglass
    If Index = 0 Then
        SQL = " SELECT SUM(I.BaseIcms) AS BaseIcms" + Chr(13)
        SQL = SQL + "  FROM EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + "  WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + "  AND   G.Data BETWEEN " + MSqlDat(MDataPri(TxtMesAno)) + " AND " + MSqlDat(MDataUlt(TxtMesAno)) + Chr(13)
        SQL = SQL + "  AND   I.BaseIcms > 0" + Chr(13)
        SQL = SQL + "  AND   SUBSTR (I.Cfop, 1,1) IN ('1')" + Chr(13)
        SQL = SQL + "  AND   G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "  AND   G.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        If MNull(TxtIncidenteEntrada) = "X" Then
            SQL = SQL + "  AND   NVL(I.Fecp,0) > 0" + Chr(13)
        End If
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtEntradas = MFormat(TblCons("BaseIcms"), "999999999999#,##")
    End If
    If Index = 1 Then
        SQL = " SELECT SUM(BaseIcms) AS BaseIcms" + Chr(13)
        SQL = SQL + "  FROM (" + Chr(13)
        SQL = SQL + "        SELECT SUM(I.BaseIcms) AS BaseIcms" + Chr(13)
        SQL = SQL + "        FROM VendaPedido V,VendaPedidoItem I" + Chr(13)
        SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND   V.DataPedido BETWEEN " + MSqlDat(MDataPri(TxtMesAno)) + " AND " + MSqlDat(MDataUlt(TxtMesAno)) + Chr(13)
        SQL = SQL + "        AND   V.EntSai = 'S'" + Chr(13)
        SQL = SQL + "        AND   I.BaseIcms > 0" + Chr(13)
        SQL = SQL + "        AND   SUBSTR (I.Cfop, 1,1) IN ('5')" + Chr(13)
        SQL = SQL + "        AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        AND   V.TipoMovimento IN (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
        If MNull(TxtIncidenteSaida) = "X" Then
            SQL = SQL + "  AND   NVL(I.Fecp,0) > 0" + Chr(13)
        End If
        SQL = SQL + "        UNION" + Chr(13)
        SQL = SQL + "        SELECT SUM(I.Total) AS BaseIcms" + Chr(13)
        SQL = SQL + "        FROM VendaEcf V,VendaEcfCupomItem I" + Chr(13)
        SQL = SQL + "        WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + "        AND   V.Data BETWEEN " + MSqlDat(MDataPri(TxtMesAno)) + " AND " + MSqlDat(MDataUlt(TxtMesAno)) + Chr(13)
        SQL = SQL + "        AND   I.Total > 0" + Chr(13)
        SQL = SQL + "        AND   SUBSTR (I.Cfop, 1,1) IN ('5')" + Chr(13)
        SQL = SQL + "        AND   V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "        )"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtSaidas = MFormat(TblCons("BaseIcms"), "999999999999#,##")
    End If
    If Index = 2 Then
       BuscarValores
    Else
       Calcular
    End If
    Screen.MousePointer = 0
End Sub
Private Sub BuscarValores()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT SUM(I.BaseIcms) AS BaseFcpEnt," + Chr(13)
    SQL = SQL + "  SUM(I.Fecp) AS ValorFcpEnt" + Chr(13)
    SQL = SQL + "  FROM   EstGems G,EstGemsItem I" + Chr(13)
    SQL = SQL + "  WHERE  G.Registro=I.Registro" + Chr(13)
    SQL = SQL + "  AND    G.Data BETWEEN " + MSqlDat(MDataPri(TxtMesAno)) + " AND    " + MSqlDat(MDataUlt(TxtMesAno)) + Chr(13)
    SQL = SQL + "  AND    SUBSTR (I.Cfop,1,1) IN ('1')" + Chr(13)
    SQL = SQL + "  AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "  AND    I.Fecp > 0" + Chr(13)
    SQL = SQL + "  AND    SUBSTR(I.Cst,2) IN ('00', '20')" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtEntradas = MFormat(TblCons("BaseFcpEnt"), "999999999999#,##")
    TxtFecpEntradas = MFormat(TblCons("ValorFcpEnt"), "999999999999#,##")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT SUM(BaseIcmsSai) AS BaseIcmsSai," + Chr(13)
    SQL = SQL + "  SUM(ValorFcpSai) AS ValorFcpSai" + Chr(13)
    SQL = SQL + "  FROM   (" + Chr(13)
    SQL = SQL + "        SELECT SUM(I.BaseIcms) AS BaseIcmsSai," + Chr(13)
    SQL = SQL + "               SUM(I.Fecp) AS ValorFcpSai" + Chr(13)
    SQL = SQL + "        FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
    SQL = SQL + "        WHERE  V.Registro=I.Registro" + Chr(13)
    SQL = SQL + "        AND    V.DataPedido BETWEEN " + MSqlDat(MDataPri(TxtMesAno)) + " AND    " + MSqlDat(MDataUlt(TxtMesAno)) + Chr(13)
    SQL = SQL + "        AND    V.EntSai='S'" + Chr(13)
    SQL = SQL + "        AND    V.Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND    I.Fecp > 0" + Chr(13)
    SQL = SQL + "        AND    (SUBSTR(I.Cst,2) IN ('00', '20')" + Chr(13)
    SQL = SQL + "        OR     SUBSTR(I.Cst,2) IN ('10', '70') AND SUBSTR(I.Cfop,2) = '411')" + Chr(13)
    SQL = SQL + "        UNION" + Chr(13)
    SQL = SQL + "        SELECT SUM(I.Total) AS BaseIcmsSai," + Chr(13)
    SQL = SQL + "               SUM(I.Valor_Fcp) AS ValorFcpSai" + Chr(13)
    SQL = SQL + "        FROM   VendaEcf V,VendaEcfCupomItem I" + Chr(13)
    SQL = SQL + "        WHERE  V.Registro=I.Registro" + Chr(13)
    SQL = SQL + "        AND    V.Data BETWEEN " + MSqlDat(MDataPri(TxtMesAno)) + " AND    " + MSqlDat(MDataUlt(TxtMesAno)) + Chr(13)
    SQL = SQL + "        AND    V.Empresa=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "        AND    I.Valor_Fcp > 0" + Chr(13)
    SQL = SQL + "        ) A" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TxtSaidas = MFormat(TblCons("BaseIcmsSai"), "999999999999#,##")
    TxtFecpSaidas = MFormat(TblCons("ValorFcpSai"), "999999999999#,##")
    '****************************************************************************************************************************
    If MVal(TxtSaidas) - MVal(TxtEntradas) > 0 Then
        TxtBaseCalculo = MFormat(MVal(TxtSaidas) - MVal(TxtEntradas), "999999999999#,##")
        TxtValorImposto = MFormat(MVal(TxtFecpSaidas) - MVal(TxtFecpEntradas), "999999999999#,##")
    Else
        TxtBaseCalculo = MFormat(0, "999999999999#,##")
        TxtValorImposto = MFormat(0, "999999999999#,##")
    End If
    '****************************************************************************************************************************
    If MVal(TxtBaseCalculo) <> 0 Then
       TxtAliquota = MFormat(MVal(TxtValorImposto) / MVal(TxtBaseCalculo) * 100, "999999#,###")
    Else
       TxtAliquota = MFormat(0, "999999#,##")
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Calcular()
'    Saldo = MVal(TxtSaidas) - MVal(TxtEntradas)
'    If Saldo < 0 Then Saldo = 0
'    TxtBaseCalculo = MFormat(Saldo, "999999999999#,##")
'    TxtValorImposto = MFormat(MVal(TxtBaseCalculo) * MVal(TxtAliquota) / 100, "999999999999#,##")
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = TxtRegistro: CpoMas(NCpo) = "##########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "MesAno": CpoTxt(NCpo) = TxtMesAno: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "IncidenteEntrada": CpoTxt(NCpo) = TxtIncidenteEntrada: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "IncidenteSaida": CpoTxt(NCpo) = TxtIncidenteSaida: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "CodApuracao": CpoTxt(NCpo) = TxtCodApuracao: CpoMas(NCpo) = "A8"
    NCpo = NCpo + 1: Cpo(NCpo) = "Entradas": CpoTxt(NCpo) = TxtEntradas: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "FecpEntradas": CpoTxt(NCpo) = TxtFecpEntradas: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Saidas": CpoTxt(NCpo) = TxtSaidas: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "FecpSaidas": CpoTxt(NCpo) = TxtFecpSaidas: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseCalculo": CpoTxt(NCpo) = TxtBaseCalculo: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Aliquota": CpoTxt(NCpo) = TxtAliquota: CpoMas(NCpo) = "999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorImposto": CpoTxt(NCpo) = TxtValorImposto: CpoMas(NCpo) = "999999999999#.##"
    '****************************************************************************************************************************
    'Screen.MousePointer = vbHourglass
    'SQL = " DELETE LivCodApuracaoVr" + Chr(13)
    'SQL = SQL + " WHERE MesAno = " + MSqlStr(TxtMesAno) + Chr(13)
    'SQL = SQL + " AND   Codigo = " + MSqlStr(CodApuracao)
    'On Error GoTo Integridade
    'AbreTabela.SqlSELECT (SQL)
    'Screen.MousePointer = 0
    '****************************************************************************************************************************
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE LivFecp WHERE Registro = " + MSqlStr(TxtRegistro)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO LivFecp(" + Chr(13)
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
        '****************************************************************************************************************************
        If MVal(TxtValorImposto) > 0 Then
                'SQL = "INSERT INTO LivCodApuracaoVr (" + Chr(13)
                'SQL = SQL + "Empresa" + ", " + Chr(13)
                'SQL = SQL + "MesAno" + ", " + Chr(13)
                'SQL = SQL + "Codigo" + ", " + Chr(13)
                'SQL = SQL + "Tipo" + ", " + Chr(13)
                'SQL = SQL + "Valor" + ", " + Chr(13)
                'SQL = SQL + "Observacao" + ") " + Chr(13)
                'SQL = SQL + "VALUES ( " + Chr(13)
                'SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
                'SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
                'SQL = SQL + MSqlStr(TxtCodApuracao) + ", " + Chr(13)
                'SQL = SQL + MSqlStr("6") + ", " + Chr(13)
                'SQL = SQL + MSqlNum(TxtValorImposto) + ", " + Chr(13)
                'SQL = SQL + MSqlStr("FECP - REG:" + TxtRegistro) + ") " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE LivFecp SET " + Chr(13)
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
        '****************************************************************************************************************************
        If MVal(TxtValorImposto) > 0 Then
            'SQL = "INSERT INTO LivCodApuracaoVr (" + Chr(13)
            'SQL = SQL + "Empresa" + ", " + Chr(13)
            'SQL = SQL + "MesAno" + ", " + Chr(13)
            'SQL = SQL + "Codigo" + ", " + Chr(13)
            'SQL = SQL + "Tipo" + ", " + Chr(13)
            'SQL = SQL + "Valor" + ", " + Chr(13)
            'SQL = SQL + "Observacao" + ") " + Chr(13)
            'SQL = SQL + "VALUES ( " + Chr(13)
            'SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
            'SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + ", " + Chr(13)
            'SQL = SQL + MSqlStr(TxtCodApuracao) + ", " + Chr(13)
            'SQL = SQL + MSqlStr("6") + ", " + Chr(13)
            'SQL = SQL + MSqlNum(TxtValorImposto) + ", " + Chr(13)
            'SQL = SQL + MSqlStr("FECP - REG:" + TxtRegistro) + ") " + Chr(13)
            'AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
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
    TxtMesAno = ""
    TxtIncidenteEntrada = ""
    TxtIncidenteSaida = ""
    TxtCodApuracao = ""
    TxtEntradas = ""
    TxtFecpEntradas = ""
    TxtSaidas = ""
    TxtFecpSaidas = ""
    TxtBaseCalculo = ""
    TxtAliquota = ""
    TxtValorImposto = ""
    CodApuracao = ""
    LblEmpresaDescricao.Caption = ""
    LblCodApuracaoDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtRegistro.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        If TxtRegistro = "" Then TxtRegistro.SetFocus: Exit Sub
        If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
        If TxtMesAno = "" Then TxtMesAno.SetFocus: Exit Sub
       'If TxtIncidenteEntrada = "" Then TxtIncidenteEntrada.SetFocus: Exit Sub
       'If TxtIncidenteSaida = "" Then TxtIncidenteSaida.SetFocus: Exit Sub
       'If TxtCodApuracao = "" Then TxtCodApuracao.SetFocus: Exit Sub
        If TxtCodApuracao = "" Then TxtCodApuracao = "00000000"
        If TxtEntradas = "" Then TxtEntradas.SetFocus: Exit Sub
        If TxtFecpEntradas = "" Then TxtFecpEntradas.SetFocus: Exit Sub
        If TxtSaidas = "" Then TxtSaidas.SetFocus: Exit Sub
        If TxtFecpSaidas = "" Then TxtFecpSaidas.SetFocus: Exit Sub
        If TxtBaseCalculo = "" Then TxtBaseCalculo.SetFocus: Exit Sub
        If TxtAliquota = "" Then TxtAliquota.SetFocus: Exit Sub
        If TxtValorImposto = "" Then TxtValorImposto.SetFocus: Exit Sub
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
        FrmLivRelFecp.Show
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridLivFecp.Show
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
            SQL = "SELECT Registro FROM CadLivFecp WHERE Registro = " + MSqlStr(TxtRegistro)
            Set TblLivFecp = AbreTabela.SqlSELECT(SQL)
            If Not (TblLivFecp.EOF) Then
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
    Limpa_Campos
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
    TblLivFecp.MoveFirst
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
    If TblLivFecp.BOF Then Exit Sub
    TblLivFecp.MovePrevious
    If TblLivFecp.BOF Then Exit Sub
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
    If TblLivFecp.EOF Then Exit Sub
    TblLivFecp.MoveNext
    If TblLivFecp.EOF Then Exit Sub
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
    TblLivFecp.MoveLast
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
    Navega.SelStart = TblLivFecp.AbsolutePosition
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
    TblLivFecp.MoveFirst
    TblLivFecp.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRegistro_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM LivFecp"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivFecp"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Registro"
    Set TblLivFecp = AbreTabela.SqlSELECT(SQL)
    TblLivFecp.MoveFirst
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
    SQL = "SELECT Count(*) FROM LivFecp"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM LivFecp"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblLivFecp = AbreTabela.SqlSELECT(SQL)
    TblLivFecp.MoveFirst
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
Private Sub TxtRegistro_Change()
    If Len(TxtRegistro) = 10 Then
       CmdCalc(2).Visible = True
    Else
       CmdCalc(2).Visible = False
    End If
End Sub
Private Sub TxtRegistro_GotFocus()
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        If TxtRegistro = "" Then
            SQL = "SELECT MAX(Registro) FROM LivFecp WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TxtRegistro = TblWorkEmp("Empresa") + Mid(MFormat(MVal(TblCons(0)) + 1, "##########"), 3)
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
        FrmGridLivFecp.Show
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
    If TxtMesAno = "" Then TxtMesAno = Format(TblWorkEmp("Data"), "MMYY")
    DispLblNavegacao
    SQL = "SELECT Registro FROM LivFecp WHERE Registro = " + MSqlStr(TxtRegistro)
    Set TblLivFecp = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivFecp.EOF) Then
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
Private Sub TxtMesAno_GotFocus()
    TxtMesAno.SelStart = 0
    TxtMesAno.SelLength = Len(TxtMesAno)
    TxtMesAno.BackColor = &H80000016
End Sub
Private Sub TxtMesAno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtMesAno_KeyPress(KeyAscii As Integer)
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
Private Sub TxtMesAno_LostFocus()
    TxtMesAno.BackColor = &H80000005
    If Len(TxtMesAno) <> 0 Then
        TxtMesAno = MFormat(TxtMesAno, "####")
    End If
    BuscarValores
End Sub
Private Sub TxtIncidenteEntrada_GotFocus()
    TxtIncidenteEntrada.SelStart = 0
    TxtIncidenteEntrada.SelLength = Len(TxtIncidenteEntrada)
    TxtIncidenteEntrada.BackColor = &H80000016
End Sub
Private Sub TxtIncidenteEntrada_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIncidenteEntrada_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtIncidenteEntrada_DblClick: KeyAscii = 0
End Sub
Private Sub TxtIncidenteEntrada_LostFocus()
    TxtIncidenteEntrada.BackColor = &H80000005
End Sub
Private Sub TxtIncidenteEntrada_DblClick()
    If Trim(TxtIncidenteEntrada) = "" Then TxtIncidenteEntrada = "X": Sendkeys "{TAB}": Exit Sub
    If TxtIncidenteEntrada = "X" Then TxtIncidenteEntrada = "": Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtIncidenteSaida_GotFocus()
    TxtIncidenteSaida.SelStart = 0
    TxtIncidenteSaida.SelLength = Len(TxtIncidenteSaida)
    TxtIncidenteSaida.BackColor = &H80000016
End Sub
Private Sub TxtIncidenteSaida_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIncidenteSaida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtIncidenteSaida_DblClick: KeyAscii = 0
End Sub
Private Sub TxtIncidenteSaida_LostFocus()
    TxtIncidenteSaida.BackColor = &H80000005
End Sub
Private Sub TxtIncidenteSaida_DblClick()
    If Trim(TxtIncidenteSaida) = "" Then TxtIncidenteSaida = "X": Sendkeys "{TAB}": Exit Sub
    If TxtIncidenteSaida = "X" Then TxtIncidenteSaida = "": Sendkeys "{TAB}": Exit Sub
End Sub

Private Sub TxtCodApuracao_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodApuracao.SelStart = 0
    TxtCodApuracao.SelLength = Len(TxtCodApuracao)
    TxtCodApuracao.BackColor = &H80000016
End Sub
Private Sub TxtCodApuracao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodApuracao = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodApuracao
        FrmGridLivCodApuracao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodApuracao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtCodApuracao_LostFocus()
    TxtCodApuracao.BackColor = &H80000005
    MensStatusBar ""
    DescricaoCodApuracao
End Sub
Private Sub DescricaoCodApuracao()
    If TxtCodApuracao = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM LivCodApuracao WHERE Codigo = " + MSqlStr(TxtCodApuracao)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCodApuracaoDescricao.Caption = TblCons("Nome")
    Else
        LblCodApuracaoDescricao.Caption = ""
        If TxtCodApuracao <> "" Then
            MsgBox "CodApuracao Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodApuracao = ""
            TxtCodApuracao.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEntradas_GotFocus()
    TxtEntradas.SelStart = 0
    TxtEntradas.SelLength = Len(TxtEntradas)
    TxtEntradas.BackColor = &H80000016
End Sub
Private Sub TxtEntradas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEntradas_KeyPress(KeyAscii As Integer)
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
Private Sub TxtEntradas_LostFocus()
    TxtEntradas.BackColor = &H80000005
    If Len(TxtEntradas) <> 0 Then
        TxtEntradas = MFormat(TxtEntradas, "999999999999#,##")
        Calcular
    End If
End Sub
Private Sub TxtFecpEntradas_GotFocus()
    TxtFecpEntradas.SelStart = 0
    TxtFecpEntradas.SelLength = Len(TxtFecpEntradas)
    TxtFecpEntradas.BackColor = &H80000016
End Sub
Private Sub TxtFecpEntradas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFecpEntradas_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFecpEntradas_LostFocus()
    TxtFecpEntradas.BackColor = &H80000005
    If Len(TxtFecpEntradas) <> 0 Then
        TxtFecpEntradas = MFormat(TxtFecpEntradas, "999999999999#,##")
        Calcular
    End If
End Sub
Private Sub TxtSaidas_GotFocus()
    TxtSaidas.SelStart = 0
    TxtSaidas.SelLength = Len(TxtSaidas)
    TxtSaidas.BackColor = &H80000016
End Sub
Private Sub TxtSaidas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSaidas_KeyPress(KeyAscii As Integer)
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
Private Sub TxtSaidas_LostFocus()
    TxtSaidas.BackColor = &H80000005
    If Len(TxtSaidas) <> 0 Then
        TxtSaidas = MFormat(TxtSaidas, "999999999999#,##")
        Calcular
    End If
End Sub
Private Sub TxtFecpSaidas_GotFocus()
    TxtFecpSaidas.SelStart = 0
    TxtFecpSaidas.SelLength = Len(TxtFecpSaidas)
    TxtFecpSaidas.BackColor = &H80000016
End Sub
Private Sub TxtFecpSaidas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFecpSaidas_KeyPress(KeyAscii As Integer)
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
Private Sub TxtFecpSaidas_LostFocus()
    TxtFecpSaidas.BackColor = &H80000005
    If Len(TxtFecpSaidas) <> 0 Then
        TxtFecpSaidas = MFormat(TxtFecpSaidas, "999999999999#,##")
        Calcular
    End If
End Sub

Private Sub TxtBaseCalculo_GotFocus()
    TxtBaseCalculo.SelStart = 0
    TxtBaseCalculo.SelLength = Len(TxtBaseCalculo)
    TxtBaseCalculo.BackColor = &H80000016
End Sub
Private Sub TxtBaseCalculo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBaseCalculo_KeyPress(KeyAscii As Integer)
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
Private Sub TxtBaseCalculo_LostFocus()
    TxtBaseCalculo.BackColor = &H80000005
    If Len(TxtBaseCalculo) <> 0 Then
        TxtBaseCalculo = MFormat(TxtBaseCalculo, "999999999999#,##")
    End If
End Sub
Private Sub TxtAliquota_GotFocus()
    TxtAliquota.SelStart = 0
    TxtAliquota.SelLength = Len(TxtAliquota)
    TxtAliquota.BackColor = &H80000016
End Sub
Private Sub TxtAliquota_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtAliquota_KeyPress(KeyAscii As Integer)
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
Private Sub TxtAliquota_LostFocus()
    TxtAliquota.BackColor = &H80000005
    If Len(TxtAliquota) <> 0 Then
        TxtAliquota = MFormat(TxtAliquota, "999999#,###")
        Calcular
    End If
End Sub
Private Sub TxtValorImposto_GotFocus()
    TxtValorImposto.SelStart = 0
    TxtValorImposto.SelLength = Len(TxtValorImposto)
    TxtValorImposto.BackColor = &H80000016
End Sub
Private Sub TxtValorImposto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorImposto_KeyPress(KeyAscii As Integer)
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
Private Sub TxtValorImposto_LostFocus()
    TxtValorImposto.BackColor = &H80000005
    If Len(TxtValorImposto) <> 0 Then
        TxtValorImposto = MFormat(TxtValorImposto, "999999999999#,##")
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub GeralRel()
    Screen.MousePointer = vbHourglass
    '***********************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpEntradaRel"
    AbreTabela.SqlSELECT (SQL)
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpSaidaRel"
    AbreTabela.SqlSELECT (SQL)
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivFecpTotRel"
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpEntradaRel AS" + Chr(13)
    SQL = SQL + " SELECT G.Empresa" + Chr(13)
    SQL = SQL + "        ,SUM(I.BaseIcms) AS BaseIcms" + Chr(13)
    SQL = SQL + "        ,I.Cfop" + Chr(13)
    SQL = SQL + "        ,I.icms" + Chr(13)
    SQL = SQL + "        ,'1,00' AS Aliquota_Fecp" + Chr(13)
    SQL = SQL + "        ,SUM((I.BASEICMS * 1) / 100) AS Deducao" + Chr(13)
    SQL = SQL + "   FROM EstGems     G" + Chr(13)
    SQL = SQL + "       ,EstGemsItem I" + Chr(13)
    SQL = SQL + "  WHERE G.Registro = i.Registro" + Chr(13)
    SQL = SQL + "    AND G.Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "    AND I.BaseIcms > 0" + Chr(13)
    SQL = SQL + "    AND SUBSTR(I.Cfop, 1, 1) IN ('1')" + Chr(13)
    SQL = SQL + "    AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "    AND G.TipoMovimento IN" + Chr(13)
    SQL = SQL + "       (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + " GROUP BY I.Cfop" + Chr(13)
    SQL = SQL + "         ,I.Icms" + Chr(13)
    SQL = SQL + "         ,G.Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpSaidaRel AS" + Chr(13)
    SQL = SQL + " SELECT Empresa" + Chr(13)
    SQL = SQL + "        ,SUM(BaseIcms) AS BaseIcms" + Chr(13)
    SQL = SQL + "        ,Icms" + Chr(13)
    SQL = SQL + "        ,Cfop" + Chr(13)
    SQL = SQL + "        ,'1,00' AS Aliquota_FECP" + Chr(13)
    SQL = SQL + "        ,SUM((BASEICMS * 1) / 100) AS Deducao" + Chr(13)
    SQL = SQL + "    FROM (SELECT V.Empresa" + Chr(13)
    SQL = SQL + "                 ,SUM(I.BaseIcms) AS BaseIcms" + Chr(13)
    SQL = SQL + "                 ,I.Icms" + Chr(13)
    SQL = SQL + "                 ,I.Cfop" + Chr(13)
    SQL = SQL + "                 ,'1' AS Aliquota_FECP" + Chr(13)
    SQL = SQL + "                 ,SUM((I.BASEICMS * 1) / 100) AS Deducao" + Chr(13)
    SQL = SQL + "             FROM VendaPedido     V" + Chr(13)
    SQL = SQL + "                 ,VendaPedidoItem I" + Chr(13)
    SQL = SQL + "            WHERE V.Registro = i.Registro" + Chr(13)
    SQL = SQL + "              AND V.DataPedido BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "              AND V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "              AND I.BaseIcms > 0" + Chr(13)
    SQL = SQL + "              AND SUBSTR(I.Cfop, 1, 1) IN ('5')" + Chr(13)
    SQL = SQL + "              AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "              AND V.TipoMovimento IN" + Chr(13)
    SQL = SQL + "                 (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "            GROUP BY I.Cfop" + Chr(13)
    SQL = SQL + "                    ,I.Icms" + Chr(13)
    SQL = SQL + "                    ,V.Empresa" + Chr(13)
    SQL = SQL + "            UNION" + Chr(13)
    SQL = SQL + "            SELECT V.Empresa" + Chr(13)
    SQL = SQL + "                  ,SUM(I.Icmsbase) AS BaseIcms" + Chr(13)
    SQL = SQL + "                  ,I.Aliquota AS Icms" + Chr(13)
    SQL = SQL + "                  ,I.Cfop" + Chr(13)
    SQL = SQL + "                  ,'1' AS Aliquota_FECP" + Chr(13)
    SQL = SQL + "                  ,SUM((I.Icmsbase * 1) / 100) AS Deducao" + Chr(13)
    SQL = SQL + "              FROM VendaEcf        V" + Chr(13)
    SQL = SQL + "                  ,VendaEcfFiscais I" + Chr(13)
    SQL = SQL + "             WHERE V.Registro = i.Registro" + Chr(13)
    SQL = SQL + "               AND V.Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "               AND I.IcmsBase > 0" + Chr(13)
    SQL = SQL + "               AND SUBSTR(I.Cfop, 1, 1) IN ('5')" + Chr(13)
    SQL = SQL + "               AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             GROUP BY I.Cfop" + Chr(13)
    SQL = SQL + "                     ,I.Aliquota" + Chr(13)
    SQL = SQL + "                     ,V.Empresa)" + Chr(13)
    SQL = SQL + "    GROUP BY Icms" + Chr(13)
    SQL = SQL + "            ,Cfop" + Chr(13)
    SQL = SQL + "            ,Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '***********************************************************************************************************************
    '***********************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivFecpTotRel AS" + Chr(13)
    SQL = SQL + "SELECT SUM(DeducaoSai - DeducaoEnt) AS ValorFECP" + Chr(13)
    SQL = SQL + "       ,A.Empresa" + Chr(13)
    SQL = SQL + "  FROM (SELECT SUM((I.BASEICMS * 1) / 100) AS DeducaoEnt" + Chr(13)
    SQL = SQL + "       ,G.Empresa" + Chr(13)
    SQL = SQL + "    FROM EstGems     G" + Chr(13)
    SQL = SQL + "        ,EstGemsItem I" + Chr(13)
    SQL = SQL + "  WHERE G.Registro = i.Registro" + Chr(13)
    SQL = SQL + "    AND G.Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "    AND I.BaseIcms > 0" + Chr(13)
    SQL = SQL + "    AND SUBSTR(I.Cfop, 1, 1) IN ('1')" + Chr(13)
    SQL = SQL + "    AND G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "    AND G.TipoMovimento IN" + Chr(13)
    SQL = SQL + "           (SELECT Codigo FROM CadTipoMovimento WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "    GROUP BY G.Empresa) a" + Chr(13)
    SQL = SQL + "  ,(SELECT sum(deducao) AS DeducaoSai" + Chr(13)
    SQL = SQL + "           ,Empresa" + Chr(13)
    SQL = SQL + "      FROM (SELECT SUM((I.BASEICMS * 1) / 100) AS Deducao" + Chr(13)
    SQL = SQL + "           ,V.Empresa" + Chr(13)
    SQL = SQL + "       FROM VendaPedido     V" + Chr(13)
    SQL = SQL + "       ,VendaPedidoItem I" + Chr(13)
    SQL = SQL + "  WHERE V.Registro = i.Registro" + Chr(13)
    SQL = SQL + "    AND V.DataPedido BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "    AND V.EntSai = 'S'" + Chr(13)
    SQL = SQL + "    AND I.BaseIcms > 0" + Chr(13)
    SQL = SQL + "    AND SUBSTR(I.Cfop, 1, 1) IN ('5')" + Chr(13)
    SQL = SQL + "    AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "    AND V.TipoMovimento IN" + Chr(13)
    SQL = SQL + "          (SELECT Codigo" + Chr(13)
    SQL = SQL + "                  From CadTipoMovimento" + Chr(13)
    SQL = SQL + "                  WHERE LivrosIcms = 'X')" + Chr(13)
    SQL = SQL + "     GROUP BY V.Empresa" + Chr(13)
    SQL = SQL + "   UNION" + Chr(13)
    SQL = SQL + "   SELECT SUM((I.Icmsbase * 1) / 100) AS Deducao" + Chr(13)
    SQL = SQL + "         ,V.Empresa" + Chr(13)
    SQL = SQL + "     FROM VendaEcf        V" + Chr(13)
    SQL = SQL + "         ,VendaEcfFiscais I" + Chr(13)
    SQL = SQL + "     WHERE V.Registro = i.Registro" + Chr(13)
    SQL = SQL + "       AND V.Data BETWEEN " + MSqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "       AND I.IcmsBase > 0" + Chr(13)
    SQL = SQL + "       AND SUBSTR(I.Cfop, 1, 1) IN ('5')" + Chr(13)
    SQL = SQL + "       AND V.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "     GROUP BY V.Empresa)" + Chr(13)
    SQL = SQL + "    GROUP BY Empresa) b" + Chr(13)
    SQL = SQL + "WHERE A.Empresa = B.Empresa" + Chr(13)
    SQL = SQL + " GROUP BY A.Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End Sub
