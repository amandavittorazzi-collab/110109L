VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmLivTipoSai 
   Caption         =   "Cadastro de Tipos Tributários de Saídas"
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
   Icon            =   "FrmLivTipoSai.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtIcms 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1575
         MaxLength       =   11
         TabIndex        =   11
         Top             =   1900
         Width           =   1320
      End
      Begin VB.TextBox TxtReducao 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6700
         MaxLength       =   11
         TabIndex        =   13
         Top             =   1900
         Width           =   1320
      End
      Begin VB.TextBox TxtTipoIpi 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1575
         MaxLength       =   2
         TabIndex        =   8
         Top             =   1600
         Width           =   420
      End
      Begin VB.TextBox TxtTipo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1575
         MaxLength       =   2
         TabIndex        =   5
         Top             =   1300
         Width           =   420
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1575
         MaxLength       =   3
         TabIndex        =   2
         Top             =   1000
         Width           =   580
      End
      Begin VB.TextBox TxtChave 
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
         Height          =   285
         Left            =   1575
         Locked          =   -1  'True
         MaxLength       =   18
         TabIndex        =   15
         Top             =   2200
         Width           =   2000
      End
      Begin VB.TextBox TxtTipoMovimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1575
         MaxLength       =   3
         TabIndex        =   17
         Top             =   2500
         Width           =   580
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   19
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
         TabIndex        =   20
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivTipoSai.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   21
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivTipoSai.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   22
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
         TabIndex        =   23
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivTipoSai.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   24
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmLivTipoSai.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   25
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmLivTipoSai.frx":2612
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   26
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptTipoMovimento 
         Caption         =   "TipoMovimento"
         Height          =   195
         Left            =   7360
         TabIndex        =   27
         Top             =   5220
         Width           =   2025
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
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmLivTipoSai.frx":49A0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Icms Aliquota :"
         Height          =   195
         Left            =   270
         TabIndex        =   10
         Top             =   1900
         Width           =   1035
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "&Redução :"
         Height          =   195
         Left            =   5700
         TabIndex        =   12
         Top             =   1900
         Width           =   750
      End
      Begin VB.Label LblIcmsAliquota 
         AutoSize        =   -1  'True
         Caption         =   "&Chave :"
         Height          =   195
         Left            =   270
         TabIndex        =   14
         Top             =   2200
         Width           =   555
      End
      Begin VB.Label LblCodigoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2145
         TabIndex        =   3
         Top             =   1000
         Width           =   5895
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "<<--- ST / TR / IS / OU "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   2100
         TabIndex        =   9
         Top             =   1600
         Width           =   2100
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Ipi:"
         Height          =   195
         Left            =   270
         TabIndex        =   7
         Top             =   1600
         Width           =   570
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Icms :"
         Height          =   195
         Left            =   270
         TabIndex        =   4
         Top             =   1300
         Width           =   780
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "<<--- ST / TR / IS / OU / RI / RO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   2100
         TabIndex        =   6
         Top             =   1300
         Width           =   2925
      End
      Begin VB.Label LblCódigo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Movimento :"
         Height          =   195
         Left            =   270
         TabIndex        =   1
         Top             =   1000
         Width           =   1230
      End
      Begin VB.Label LblTipo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Movimento :"
         Height          =   195
         Left            =   270
         TabIndex        =   16
         Top             =   2500
         Width           =   1230
      End
      Begin VB.Label LblTipoMovimentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2160
         TabIndex        =   18
         Top             =   2500
         Width           =   5895
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   28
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
         NumButtons      =   9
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
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmLivTipoSai"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblLivTipoSai As Recordset
Dim TblLivTipoSaiAux As Recordset
Dim Chave As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1).Text = Me.Caption
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
   MDIForm1.StatusBar1.Panels(1).Text = Me.Caption
   MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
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
    OptTipoMovimento.Visible = False
    OptCodigo.Visible = False
    OptTipoMovimento.Value = False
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
End Sub
Private Sub Ativa_Campos()
    TxtChave.Enabled = True
    TxtCodigo.Enabled = True
    TxtTipoIpi.Enabled = True
    TxtTipo.Enabled = True
    TxtIcms.Enabled = True
    TxtReducao.Enabled = True
    TxtTipoMovimento.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtChave.Enabled = False
    TxtCodigo.Enabled = False
    TxtTipoIpi.Enabled = False
    TxtTipo.Enabled = False
    TxtIcms.Enabled = False
    TxtReducao.Enabled = False
    TxtTipoMovimento.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM LivTipoSai WHERE Chave = " + AspTip + TblLivTipoSai("Chave") + AspTip
    SQLExecutar SQL
    Set TblLivTipoSaiAux = Comando.Execute
    If Not (IsNull(TblLivTipoSaiAux("Chave"))) Then TxtChave.Text = Trim(TblLivTipoSaiAux("Chave")) Else TxtChave.Text = ""
    If Not (IsNull(TblLivTipoSaiAux("Codigo"))) Then TxtCodigo.Text = Trim(TblLivTipoSaiAux("Codigo")) Else TxtCodigo.Text = ""
    If Not (IsNull(TblLivTipoSaiAux("Tipoipi"))) Then TxtTipoIpi.Text = Trim(TblLivTipoSaiAux("Tipoipi")) Else TxtTipoIpi.Text = ""
    If Not (IsNull(TblLivTipoSaiAux("Tipo"))) Then TxtTipo.Text = Trim(TblLivTipoSaiAux("Tipo")) Else TxtTipo.Text = ""
    If Not (IsNull(TblLivTipoSaiAux("Icms"))) Then MascTip = "999999#": MascCpo = Trim(TblLivTipoSaiAux("Icms")): Mascara: TxtIcms.Text = MascRet
    If Not (IsNull(TblLivTipoSaiAux("Reducao"))) Then MascTip = "999999#,####": MascCpo = Trim(TblLivTipoSaiAux("Reducao")): Mascara: TxtReducao.Text = MascRet
    If Not (IsNull(TblLivTipoSaiAux("Tipomovimento"))) Then TxtTipoMovimento.Text = Trim(TblLivTipoSaiAux("Tipomovimento")) Else TxtTipoMovimento.Text = ""
    DescricaoCodigo
    DescricaoTipomovimento
    Chave = TxtChave.Text
End Sub
Private Sub Gravar_Tabela()
   Dim Mult As Boolean
   Dim Cpo(99) As String
   Dim CpoDad As String
   Dim CpoMas(99) As String
   Dim CpoTxt(99) As String
   Dim CpoOk As Boolean
   NCpo = 0
   NCpo = NCpo + 1: Cpo(NCpo) = "Chave": CpoTxt(NCpo) = TxtChave: CpoMas(NCpo) = "A18"
   NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "###"
   NCpo = NCpo + 1: Cpo(NCpo) = "Tipoipi": CpoTxt(NCpo) = TxtTipoIpi: CpoMas(NCpo) = "A2"
   NCpo = NCpo + 1: Cpo(NCpo) = "Tipo": CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "A2"
   NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = TxtIcms: CpoMas(NCpo) = "999999#"
   NCpo = NCpo + 1: Cpo(NCpo) = "Reducao": CpoTxt(NCpo) = TxtReducao: CpoMas(NCpo) = "999999#.####"
   NCpo = NCpo + 1: Cpo(NCpo) = "Tipomovimento": CpoTxt(NCpo) = TxtTipoMovimento: CpoMas(NCpo) = "###"
   If Opcao = "E" Then
       Screen.MousePointer = vbHourglass
       SQL = "DELETE FROM LivTipoSai WHERE Chave=" + AspTip + TxtChave.Text + AspTip
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
       Exit Sub
   End If
   If Opcao = "I" Then
       Screen.MousePointer = vbHourglass
       '*********************** MULTIUSUARIO ***************************
       SQL = "SELECT Max(Chave) FROM LivTipoSai"
       SQLExecutar SQL
       Set TblCons = Comando.Execute
       MaxChave = 0
       If Not (TblCons.EOF) Then MaxChave = TblCons(0)
       Set TblCons = Nothing
       '****************************************************************
       Mult = False
10     SQL = "SELECT * FROM LivTipoSai WHERE Chave = " + AspTip + TxtChave.Text + AspTip
       SQLExecutar SQL
       Set TblCons = Comando.Execute
       If Not (TblCons.EOF) Then
           Set TblCons = Nothing
           Mult = True
           If Val(TxtChave.Text) < Val(MaxChave) Then TxtChave.Text = MaxChave
           TxtChave.Text = CStr(Val(TxtChave.Text) + 1)
           MascTip = "A18": MascCpo = TxtChave.Text: Mascara: TxtChave.Text = MascRet
           CpoTxt(1) = TxtChave.Text
           GoTo 10
       End If
       Set TblCons = Nothing
       SQL = "INSERT INTO LivTipoSai(" + Chr(13)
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
                   CpoDad = AspTip + Trim(MascRet) + AspTip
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
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
       If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção"
       Exit Sub
   End If
   If Opcao <> "I" Then
       Screen.MousePointer = vbHourglass
       SQL = "UPDATE LivTipoSai SET " + Chr(13)
       For A = 1 To NCpo
           If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                   MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                   CpoDad = AspTip + MascRet + AspTip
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
       SQL = SQL + Chr(13) + "WHERE Chave=" + AspTip + Chave + AspTip
       SQLExecutar (SQL)
       Comando.Execute
       Screen.MousePointer = 0
   End If
End Sub
Private Sub Limpa_Campos()
    TxtChave.Text = ""
    TxtCodigo.Text = ""
    TxtTipoIpi.Text = ""
    TxtTipo.Text = ""
    TxtIcms.Text = ""
    TxtReducao.Text = ""
    TxtTipoMovimento.Text = ""
    LblCodigoDescricao.Caption = ""
    LblTipoMovimentoDescricao.Caption = ""
    FocoPoint = False
    TxtChave.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtChave.Text = "" Then TxtChave.SetFocus: Exit Sub
    If TxtCodigo.Text = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtTipoIpi.Text = "" Then TxtTipoIpi.SetFocus: Exit Sub
    If TxtTipo.Text = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtIcms.Text = "" Then TxtIcms.SetFocus: Exit Sub
    If TxtReducao.Text = "" Then TxtReducao.SetFocus: Exit Sub
    If TxtTipoMovimento.Text = "" Then TxtTipoMovimento.SetFocus: Exit Sub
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
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
   End If
   If Button.Key = "CmdExcluir" Then
       Opcao = "E"
       Desativa_Botao
       Gravar.Caption = "&Excluir"
       Gravar.Enabled = False
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
   End If
   If Button.Key = "CmdAlterar" Then
       Opcao = "A"
       Desativa_Botao
       Gravar.Caption = "&Alterar"
       Gravar.Enabled = False
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
   End If
   If Button.Key = "CmdVerificar" Then
       Opcao = "V"
       Desativa_Botao
       Gravar.Caption = "&Ok"
       Gravar.Enabled = False
       Ativa_Campos
       Limpa_Campos
       TxtCodigo.SetFocus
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
       OptTipoMovimento.Visible = True
       OptCodigo.Visible = True
       Navega.Visible = True
       OptTipoMovimento.SetFocus
   End If
   If Button.Key = "CmdListar" Then
      Screen.MousePointer = vbHourglass
      If DelTip = False Then
         Imprimir.Connect = ";pwd=" + SenhaMdb
         Imprimir.DataFiles(0) = CaminhoSistema + ArquivoMdb
      Else
         Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
      End If
      Imprimir.ReportFileName = CaminhoRelatorio + "LivTipoSai.Rpt"
      Imprimir.WindowTitle = "Relatório de Cadastro de LivTipoSai"
      Imprimir.Action = 1
      Screen.MousePointer = 0
   End If
   If Button.Key = "CmdGrid" Then
       FrmGridLivTipoSai.Show
   End If
   If Button.Key = "CmdSair" Then
       Unload Me
   End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
         If Chave <> TxtChave.Text Then
             SQL = "SELECT Chave FROM LivTipoSai Where Chave = " + AspTip + TxtChave.Text + AspTip
             SQLExecutar (SQL)
             Set TblLivTipoSai = Comando.Execute
             If Not (TblLivTipoSai.EOF) Then
               MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
    OptTipoMovimento_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    If Opcao <> "I" Then
       Limpa_Campos
    End If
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
    TblLivTipoSai.MoveFirst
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
    If TblLivTipoSai.BOF Then Exit Sub
    TblLivTipoSai.MovePrevious
    If TblLivTipoSai.BOF Then Exit Sub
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
    If TblLivTipoSai.EOF Then Exit Sub
    TblLivTipoSai.MoveNext
    If TblLivTipoSai.EOF Then Exit Sub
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
    TblLivTipoSai.MoveLast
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
    Navega.SelStart = TblLivTipoSai.AbsolutePosition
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
    TblLivTipoSai.MoveFirst
    TblLivTipoSai.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptTipoMovimento_Click()
   Screen.MousePointer = vbHourglass
   Limpa_Campos
   On Error Resume Next
   Navega.Min = 0
   SQL = "SELECT Count(*) FROM LivTipoSai"
   SQLExecutar (SQL)
   Set TblCons = Comando.Execute
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '-----------------------------------------------------------------------------------------
   SQL = "SELECT Chave FROM LivTipoSai ORDER BY Chave"
   SQLExecutar (SQL)
   Set TblLivTipoSai = Comando.Execute
   TblLivTipoSai.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
   Proximo.SetFocus
End Sub
Private Sub OptTipoMovimento_KeyPress(KeyAscii As Integer)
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
   SQL = "SELECT Count(*) FROM LivTipoSai"
   SQLExecutar (SQL)
   Set TblCons = Comando.Execute
   If Not IsNull(TblCons(0)) Then
      Navega.Max = TblCons(0)
   Else
      Navega.Max = 1
   End If
   Set TblCons = Nothing
   '-----------------------------------------------------------------------------------------
   SQL = "SELECT Chave FROM LivTipoSai ORDER BY Codigo"
   SQLExecutar (SQL)
   Set TblLivTipoSai = Comando.Execute
   TblLivTipoSai.MoveFirst
   Screen.MousePointer = 0
   Ler_Tabela
   NavegaPosicao
   Proximo.SetFocus
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtChave_GotFocus()
    TxtChave.SelStart = 0
    TxtChave.SelLength = Len(TxtChave.Text)
    TxtChave.BackColor = &H80000016
End Sub
Private Sub TxtChave_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtChave_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtChave_LostFocus()
    TxtChave.BackColor = &H80000005
    If Opcao = "C" Then
           Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtChave.Text = "" Then Exit Sub
    SQL = "SELECT Chave FROM LivTipoSai Where Chave = " + AspTip + TxtChave.Text + AspTip
    SQLExecutar (SQL)
    Set TblLivTipoSai = Comando.Execute
    If Not (TblLivTipoSai.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo.Text)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
       TxtCodigo.Text = ""
       FocoPoint = True
       Set Foco = Me.TxtCodigo
       FrmGridCodigo.Show
   End If
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCodigo.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtCodigo.Text: Mascara: TxtCodigo.Text = MascRet
        DescricaoCodigo
        MontaChave
    End If
End Sub
Private Sub DescricaoCodigo()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE CODIGO = " + AspTip + TxtCodigo.Text + AspTip
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    If Not (TblCons.EOF) Then
            LblCodigoDescricao.Caption = TblCons("Nome")
    Else
            LblCodigoDescricao.Caption = ""
            If TxtCodigo.Text <> "" Then
                 MsgBox "Codigo Não Cadastrado", vbExclamation, "Atenção"
                 TxtCodigo.SetFocus
            End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipoipi_GotFocus()
    TxtTipoIpi.SelStart = 0
    TxtTipoIpi.SelLength = Len(TxtTipoIpi.Text)
    TxtTipoIpi.BackColor = &H80000016
End Sub
Private Sub TxtTipoipi_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipoipi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoipi_LostFocus()
    TxtTipoIpi.BackColor = &H80000005
    If TxtTipoIpi <> "" Then
       If Not (TxtTipoIpi = "ST" Or TxtTipoIpi = "TR" Or TxtTipoIpi = "IS" Or TxtTipoIpi = "OU") Then
           TxtTipoIpi.SetFocus
       End If
    End If
    If TxtTipoIpi <> "" Then MontaChave
End Sub
Private Sub TxtIcms_GotFocus()
    TxtIcms.SelStart = 0
    TxtIcms.SelLength = Len(TxtIcms.Text)
    TxtIcms.BackColor = &H80000016
End Sub
Private Sub TxtIcms_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIcms_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIcms_LostFocus()
    TxtIcms.BackColor = &H80000005
    If Len(TxtIcms.Text) <> 0 Then
        MascTip = "999999#": MascCpo = TxtIcms.Text: Mascara: TxtIcms.Text = MascRet
        MontaChave
    End If
End Sub
Private Sub TxtReducao_GotFocus()
    TxtReducao.SelStart = 0
    TxtReducao.SelLength = Len(TxtReducao.Text)
    TxtReducao.BackColor = &H80000016
End Sub
Private Sub TxtReducao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtReducao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtReducao_LostFocus()
    TxtReducao.BackColor = &H80000005
    If Len(TxtReducao.Text) <> 0 Then
        MascTip = "99999#,####": MascCpo = TxtReducao.Text: Mascara: TxtReducao.Text = MascRet
        If MascVal(TxtIcms) = 0 And MascVal(TxtReducao) <> 0 Then
            MsgBox "Não é possível reduzir aliquota 0%", vbExclamation, "Atenção"
            TxtReducao.SetFocus
            Exit Sub
        End If
        MontaChave
    End If
End Sub
Private Sub TxtTipo_GotFocus()
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo.Text)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    If TxtTipo <> "" Then
       If Not (TxtTipo = "ST" Or TxtTipo = "TR" Or TxtTipo = "IS" Or TxtTipo = "OU" Or TxtTipo = "RI" Or TxtTipo = "RO") Then
           TxtTipo.SetFocus
       End If
    End If
    If TxtTipo <> "" Then MontaChave
End Sub
Private Sub MontaChave()
    If TxtCodigo <> "" And TxtTipo <> "" And TxtTipoIpi <> "" And TxtIcms <> "" And TxtReducao <> "" Then
        MascTip = "##": MascCpo = TxtIcms.Text: Mascara: Icms = MascRet
        If CDbl(TxtReducao) <> 100 Then
            MascTip = "#####": MascCpo = CStr(CDbl(TxtReducao) * 1000): Mascara: Reducao = MascRet
        Else
            Reducao = "10000"
        End If
        TxtChave = TxtCodigo + "-" + TxtTipo + "-" + TxtTipoIpi + "-" + Icms + "-" + Reducao
    End If
End Sub
Private Sub TxtTipomovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento.Text)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipomovimento_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
       TxtTipoMovimento.Text = ""
       FocoPoint = True
       Set Foco = Me.TxtTipoMovimento
       FrmGridCadTipoMovimento.Show
   End If
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipomovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipomovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento.Text: Mascara: TxtTipoMovimento.Text = MascRet
        DescricaoTipomovimento
    End If
End Sub
Private Sub DescricaoTipomovimento()
    On Error Resume Next
    SQL = "SELECT * FROM CadTipoMovimento WHERE CODIGO = " + AspTip + TxtTipoMovimento.Text + AspTip
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    If Not (TblCons.EOF) Then
            LblTipoMovimentoDescricao.Caption = TblCons("Nome")
    Else
            LblTipoMovimentoDescricao.Caption = ""
            If TxtTipoMovimento.Text <> "" Then
                 MsgBox "Tipomovimento Não Cadastrado", vbExclamation, "Atenção"
                ' TxtTipoMovimento.SetFocus
            End If
    End If
    Set TblCons = Nothing
End Sub

