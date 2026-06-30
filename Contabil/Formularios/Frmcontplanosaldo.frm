VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContPlanoSaldo 
   Caption         =   "Cadastro de Plano de Contas"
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
   Icon            =   "FrmContPlanoSaldo.frx":0000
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
      Begin VB.TextBox TxtRedutor 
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
         Left            =   1380
         MaxLength       =   7
         TabIndex        =   2
         Top             =   1000
         Width           =   840
      End
      Begin VB.TextBox TxtClassificacao 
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
         ForeColor       =   &H000000C0&
         Height          =   285
         Left            =   5760
         MaxLength       =   13
         TabIndex        =   6
         Top             =   1600
         Width           =   1620
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   1380
         MaxLength       =   50
         TabIndex        =   8
         Top             =   1900
         Width           =   6000
      End
      Begin VB.TextBox TxtElementar 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1380
         MaxLength       =   1
         TabIndex        =   4
         Top             =   1600
         Width           =   250
      End
      Begin VB.TextBox TxtNivel 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1380
         MaxLength       =   3
         TabIndex        =   10
         Top             =   2200
         Width           =   580
      End
      Begin VB.TextBox TxtUMovimento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   6180
         MaxLength       =   10
         TabIndex        =   12
         Top             =   2200
         Width           =   1200
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   90
         TabIndex        =   13
         Top             =   5150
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
         TabIndex        =   14
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPlanoSaldo.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   15
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPlanoSaldo.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   16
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
         TabIndex        =   17
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPlanoSaldo.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   18
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmContPlanoSaldo.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   19
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmContPlanoSaldo.frx":2612
      End
      Begin VB.OptionButton OptRedutor 
         Caption         =   "Redutor"
         Height          =   195
         Left            =   5535
         TabIndex        =   20
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptDescricao 
         Caption         =   "Descrição"
         Height          =   195
         Left            =   9480
         TabIndex        =   21
         Top             =   5220
         Width           =   1350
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
               Picture         =   "FrmContPlanoSaldo.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlanoSaldo.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlanoSaldo.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlanoSaldo.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlanoSaldo.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlanoSaldo.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlanoSaldo.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContPlanoSaldo.frx":49A0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.OptionButton OptClassificacao 
         Caption         =   "Classificação"
         Height          =   195
         Left            =   7170
         TabIndex        =   23
         Top             =   5220
         Width           =   1350
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "(B)ásica  (E)lementar"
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
         Left            =   1830
         TabIndex        =   24
         Top             =   1650
         Width           =   1785
      End
      Begin VB.Label LblRedutor 
         AutoSize        =   -1  'True
         Caption         =   "&Redutor :"
         Height          =   195
         Left            =   210
         TabIndex        =   1
         Top             =   1000
         Width           =   660
      End
      Begin VB.Label LblClassificacao 
         AutoSize        =   -1  'True
         Caption         =   "&Classificação :"
         Height          =   195
         Left            =   4500
         TabIndex        =   5
         Top             =   1605
         Width           =   1020
      End
      Begin VB.Label LblDescricao 
         AutoSize        =   -1  'True
         Caption         =   "&Descrição :"
         Height          =   195
         Left            =   210
         TabIndex        =   7
         Top             =   1905
         Width           =   810
      End
      Begin VB.Label LblElementar 
         AutoSize        =   -1  'True
         Caption         =   "&Elementar :"
         Height          =   195
         Left            =   210
         TabIndex        =   3
         Top             =   1605
         Width           =   795
      End
      Begin VB.Label LblNivel 
         AutoSize        =   -1  'True
         Caption         =   "&Nível :"
         Height          =   195
         Left            =   210
         TabIndex        =   9
         Top             =   2205
         Width           =   480
      End
      Begin VB.Label LblUMmovimento 
         AutoSize        =   -1  'True
         Caption         =   "&Ultimo Movimento :"
         Height          =   195
         Left            =   4500
         TabIndex        =   11
         Top             =   2205
         Width           =   1350
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   22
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
Attribute VB_Name = "FrmContPlanoSaldo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblContPlano As Recordset
Dim TblContPlanoAux As Recordset
Dim Redutor As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    '------------------------------------------------------------
    SQL = "SELECT Redutor FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Redutor = " + AspTip + "00000-0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa  =  " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
       SQL = "INSERT INTO ContPlano (" + Chr(13)
             SQL = SQL + "Redutor," + Chr(13)
             SQL = SQL + "Classificacao," + Chr(13)
             SQL = SQL + "Descricao," + Chr(13)
             SQL = SQL + "Elementar," + Chr(13)
             SQL = SQL + "Nivel," + Chr(13)
             SQL = SQL + "UMovimento," + Chr(13)
             SQL = SQL + "Empresa," + Chr(13)
             SQL = SQL + "Grupo," + Chr(13)
             SQL = SQL + "GrupoGeral)" + Chr(13)
             SQL = SQL + "VALUES (" + Chr(13)
             SQL = SQL + AspTip + "00000-0" + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + "             " + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + "             " + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + "E" + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + "000" + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + "" + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + TblWorkEmp("Empresa") + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + "000001" + AspTip + "," + Chr(13)
             SQL = SQL + AspTip + "0" + AspTip + ")" + Chr(13)
             SQLExecutar SQL
             Comando.Execute
    End If
    Set TblCons = Nothing
 '  AjustarClassificacao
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
    OptRedutor.Visible = False
    OptClassificacao.Visible = False
    OptDescricao.Visible = False
    OptRedutor.Value = False
    OptDescricao.Value = False
    OptClassificacao.Value = False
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
    TxtRedutor.Enabled = True
    TxtClassificacao.Enabled = True
    TxtDescricao.Enabled = True
    TxtElementar.Enabled = True
    TxtNivel.Enabled = True
    TxtUMovimento.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtRedutor.Enabled = False
    TxtClassificacao.Enabled = False
    TxtDescricao.Enabled = False
    TxtElementar.Enabled = False
    TxtNivel.Enabled = False
    TxtUMovimento.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Redutor = " + AspTip + TblContPlano("Redutor") + AspTip
    Set TblContPlanoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblContPlanoAux("Redutor"))) Then TxtRedutor.Text = Trim(TblContPlanoAux("Redutor")) Else TxtRedutor.Text = ""
    If Not (IsNull(TblContPlanoAux("Classificacao"))) Then TxtClassificacao.Text = Trim(TblContPlanoAux("Classificacao")) Else TxtClassificacao.Text = ""
    If Not (IsNull(TblContPlanoAux("Descricao"))) Then TxtDescricao.Text = Trim(TblContPlanoAux("Descricao")) Else TxtDescricao.Text = ""
    If Not (IsNull(TblContPlanoAux("Elementar"))) Then TxtElementar.Text = Trim(TblContPlanoAux("Elementar")) Else TxtElementar.Text = ""
    If Not (IsNull(TblContPlanoAux("Nivel"))) Then TxtNivel.Text = Trim(TblContPlanoAux("Nivel")) Else TxtNivel.Text = ""
    If Not (IsNull(TblContPlanoAux("UMovimento"))) Then TxtUMovimento.Text = Trim(TblContPlanoAux("UMovimento")) Else TxtUMovimento.Text = ""
    Redutor = TxtRedutor.Text
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Redutor": CpoTxt(NCpo) = TxtRedutor: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TblWorkEmp("Empresa"): CpoMas(NCpo) = "A2"
    NCpo = NCpo + 1: Cpo(NCpo) = "Classificacao": CpoTxt(NCpo) = TxtClassificacao: CpoMas(NCpo) = "A13"
    NCpo = NCpo + 1: Cpo(NCpo) = "Descricao": CpoTxt(NCpo) = TxtDescricao: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Elementar": CpoTxt(NCpo) = TxtElementar: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nivel": CpoTxt(NCpo) = TxtNivel: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "UMovimento": CpoTxt(NCpo) = TxtUMovimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Grupo": CpoTxt(NCpo) = Left(TxtClassificacao, 6): CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: Cpo(NCpo) = "GrupoGeral": CpoTxt(NCpo) = Left(TxtClassificacao, 1): CpoMas(NCpo) = "#"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Redutor=" + AspTip + TxtRedutor.Text + AspTip
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '*********************** MULTIUSUARIO ***************************
        SQL = "SELECT Max(Redutor) FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Redutor=" + AspTip + TxtRedutor.Text + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxRegistro = 0
        If Not (TblCons.EOF) Then MaxRedutor = TblCons(0)
        Set TblCons = Nothing
        '****************************************************************
        Mult = False
10      SQL = "SELECT * FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Redutor=" + AspTip + TxtRedutor.Text + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If Val(Left(TxtRedutor.Text, 5)) < Val(Left(MaxRegistro, 5)) Then TxtRedutor.Text = MaxRegistro
            TxtRedutor.Text = CStr(Val(Left(TxtRedutor.Text, 5)) + 1)
            MascTip = "#####": MascCpo = TxtRedutor.Text: Mascara: TxtRedutor.Text = MascRet
            CalcDac
            CpoTxt(1) = TxtRedutor.Text
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = "INSERT INTO ContPlano(" + Chr(13)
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
        SQL = "UPDATE ContPlano SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Redutor=" + AspTip + Redutor + AspTip
        SQLExecutar (SQL)
        Comando.Execute
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtRedutor.Text = ""
    TxtClassificacao.Text = ""
    TxtDescricao.Text = ""
    TxtElementar.Text = ""
    TxtNivel.Text = ""
    TxtUMovimento.Text = ""
    FocoPoint = False
    TxtRedutor.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtRedutor.Text = "" Then TxtRedutor.SetFocus: Exit Sub
    If TxtClassificacao.Text = "" Then TxtClassificacao.SetFocus: Exit Sub
    If TxtDescricao.Text = "" Then TxtDescricao.SetFocus: Exit Sub
    If TxtElementar.Text = "" Then TxtElementar.SetFocus: Exit Sub
    If TxtNivel.Text = "" Then TxtNivel.SetFocus: Exit Sub
    'If TxtUMovimento.Text = "" Then TxtUMovimento.SetFocus: Exit Sub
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
        TxtRedutor.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRedutor.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRedutor.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtRedutor.SetFocus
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
        OptRedutor.Visible = True
        OptClassificacao.Visible = True
        OptDescricao.Visible = True
        Navega.Visible = True
        OptRedutor.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If DelTip = False Then
            Imprimir.Connect = ";pwd=" + SenhaMdb
            Imprimir.DataFiles(0) = CaminhoSistema + ArquivoMdb
        Else
            Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        End If
        Imprimir.ReportFileName = CaminhoRelatorio + "ContPlano.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de ContPlano"
        Imprimir.SelectionFormula = "{ContPlano.Empresa} = " + Chr(34) + TblWorkEmp("Empresa") + Chr(34)
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContPlano.Show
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
        If Redutor <> TxtRedutor.Text Then
            SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Redutor=" + AspTip + TxtRedutor.Text + AspTip
            Set TblContPlano = AbreTabela.SqlSELECT(SQL)
            If Not (TblContPlano.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção"
                TxtRedutor.SetFocus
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
    OptRedutor_Click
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
    TxtRedutor.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblContPlano.MoveFirst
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
    If TblContPlano.BOF Then Exit Sub
    TblContPlano.MovePrevious
    If TblContPlano.BOF Then Exit Sub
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
    If TblContPlano.EOF Then Exit Sub
    TblContPlano.MoveNext
    If TblContPlano.EOF Then Exit Sub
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
    TblContPlano.MoveLast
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
    Navega.SelStart = TblContPlano.AbsolutePosition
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
    TblContPlano.MoveFirst
    TblContPlano.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptRedutor_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " ORDER BY Redutor"
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    TblContPlano.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptRedutor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptDescricao_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " ORDER BY Descricao"
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    TblContPlano.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptClassificacao_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '-----------------------------------------------------------------------------------------
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " ORDER BY Classificacao"
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    TblContPlano.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptClassificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtRedutor_GotFocus()
    If Opcao = "I" Then
        SQL = "SELECT Max(ContPlano.Redutor) AS Redutor FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
        Set TblContPlano = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblContPlano("Redutor")) Then
            TxtRedutor.Text = "1"
        Else
            TxtRedutor.Text = CStr(Val(TblContPlano("Redutor")) + 1)
        End If
        MascTip = "#####": MascCpo = TxtRedutor.Text: Mascara: TxtRedutor.Text = MascRet
        CalcDac
    End If
    MensStatusBar "[F1]-Grid"
    TxtRedutor.SelStart = 0
    TxtRedutor.SelLength = Len(TxtRedutor.Text)
    TxtRedutor.BackColor = &H80000016
End Sub
Private Sub TxtRedutor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRedutor.Text = ""
        FocoPoint = True
        Set Foco = Me.TxtRedutor
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRedutor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRedutor_LostFocus()
    TxtRedutor.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtRedutor.Text = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtRedutor.Text = "" Then Exit Sub
    MascTip = "#####-#": MascCpo = TxtRedutor.Text: Mascara: TxtRedutor.Text = MascRet
    SQL = "SELECT Redutor FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Redutor = " + AspTip + TxtRedutor.Text + AspTip
    Set TblContPlano = AbreTabela.SqlSELECT(SQL)
    If Not (TblContPlano.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção"
            Limpa_Campos
            TxtRedutor.SetFocus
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
            TxtRedutor.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtClassificacao_GotFocus()
    If TxtClassificacao <> "" And TxtRedutor <> "" Then
        If TxtElementar = "E" Then
           TxtClassificacao = Left(TxtClassificacao, 6) + TxtRedutor
        Else
           TxtClassificacao = Trim(Left(TxtClassificacao, 6))
        End If
    End If
    TxtClassificacao.SelStart = 0
    TxtClassificacao.SelLength = Len(TxtClassificacao.Text)
    TxtClassificacao.BackColor = &H80000016
End Sub
Private Sub TxtClassificacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtClassificacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtClassificacao_LostFocus()
    TxtClassificacao.BackColor = &H80000005
    If TxtClassificacao <> "" Then
        If TxtElementar = "E" Then
           TxtClassificacao = Left(TxtClassificacao, 6) + TxtRedutor
        Else
           TxtClassificacao = Trim(Left(TxtClassificacao, 6))
        End If
        TestaClassificacao
    End If
End Sub
Private Sub TestaClassificacao()
    Dim GrauConta As Integer
    Cpo = ""
    For A = 1 To Len(TxtClassificacao)
        If Mid(TxtClassificacao, A, 1) >= "0" And Mid(TxtClassificacao, A, 1) <= "9" Then
            Cpo = Cpo + Mid(TxtClassificacao, A, 1)
        End If
        If Mid(TxtClassificacao, A, 1) = "-" Then
            Cpo = Cpo + Mid(TxtClassificacao, A, 1)
        End If
    Next A
    TxtClassificacao = Cpo
    GrauConta = Len(Trim(TxtClassificacao))
    If Not (GrauConta = 1 Or GrauConta = 2 Or GrauConta = 4 Or GrauConta = 6 Or GrauConta = 13) Then
        MsgBox "             GrauConta INVALIDO !!!  USE OS FORMATOS ..." + Chr(13) + Chr(13) + "X ou X . X ou X . X . XX ou X . X . XX . XX ou X . X . XX . XX . XXXXX - X", vbExclamation, "Atenção"
        TxtClassificacao.SetFocus
        Exit Sub
    End If
    If TxtClassificacao <> "" Then
        If Len(Trim(TxtClassificacao)) > 6 Then
            TxtElementar = "E"
        Else
            TxtElementar = "B"
        End If
    End If
    If Opcao = "A" Then
        If TblContPlanoAux("Classificacao") = TxtClassificacao Then GoTo 50
    End If
    SQL = "SELECT * FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Classificacao = " + AspTip + TxtClassificacao.Text + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        MsgBox "JÁ CADASTRADO PARA A CONTA : " + TblCons("Redutor") + Chr(13) + Chr(13) + MCenterSt(TblCons("Descricao"), 50), vbInformation, "Atenção"
        Set TblCons = Nothing
        TxtClassificacao.SetFocus
        Exit Sub
    End If
    Set TblCons = Nothing
50
    If Len(Trim(TxtClassificacao)) = 1 Then Exit Sub
    GrauConta = 1
100
    Conta = Left(TxtClassificacao, GrauConta)
    SQL = "SELECT Redutor  FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Classificacao = " + AspTip + Conta + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "FAVOR CADASTRAR A CONTA COM A CLASSIFICAÇÃO : " + Conta, vbInformation, "Atenção"
        Set TblCons = Nothing
        TxtClassificacao.SetFocus
        Exit Sub
    End If
    If GrauConta = 1 Then GrauConta = 2: GoTo 200
    If GrauConta = 2 Then GrauConta = 4: GoTo 200
    If GrauConta = 4 Then GrauConta = 6: GoTo 200
    If GrauConta = 6 Then GrauConta = 13: GoTo 200
200
    If Len(Trim(Left(TxtClassificacao, GrauConta))) = Len(Trim(TxtClassificacao)) Then Exit Sub
    GoTo 100
End Sub
Private Sub TxtDescricao_GotFocus()
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao.Text)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
End Sub
Private Sub TxtElementar_GotFocus()
    TxtElementar.SelStart = 0
    TxtElementar.SelLength = Len(TxtElementar.Text)
    TxtElementar.BackColor = &H80000016
End Sub
Private Sub TxtElementar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtElementar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtElementar_LostFocus()
    TxtElementar.BackColor = &H80000005
    If TxtElementar <> "" Then
        If Not (TxtElementar = "B" Or TxtElementar = "E") Then
            TxtElementar.SetFocus
        End If
    End If
End Sub
Private Sub TxtNivel_GotFocus()
    TxtNivel.SelStart = 0
    TxtNivel.SelLength = Len(TxtNivel.Text)
    TxtNivel.BackColor = &H80000016
End Sub
Private Sub TxtNivel_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNivel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNivel_LostFocus()
    TxtNivel.BackColor = &H80000005
    If Len(TxtNivel.Text) <> 0 Then
        MascTip = "###": MascCpo = TxtNivel.Text: Mascara: TxtNivel.Text = MascRet
    End If
End Sub
Private Sub TxtUMovimento_GotFocus()
    If Opcao = "I" And (TxtUMovimento.Text = "" Or Val(TxtUMovimento.Text) = 0) Then
        TxtUMovimento.Text = CStr(TblWorkEmp("Data"))
    End If
    TxtUMovimento.SelStart = 0
    TxtUMovimento.SelLength = Len(TxtUMovimento.Text)
    TxtUMovimento.BackColor = &H80000016
End Sub
Private Sub TxtUMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUMovimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtUMovimento_LostFocus()
    TxtUMovimento.BackColor = &H80000005
    If Len(TxtUMovimento.Text) <> 0 Then
        Set Foco = Me.TxtUMovimento
        MascTip = "##/##/####": MascCpo = TxtUMovimento.Text: Mascara: TxtUMovimento.Text = MascRet
    End If
End Sub
Private Sub CalcDac()
    If Val(TxtRedutor.Text) = 0 Then TxtRedutor.Text = "": Exit Sub
    Calcular = 0: WZA = Left(TxtRedutor.Text, 5)
    For AA = 1 To Len(WZA)
        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
    Next AA
    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
    TxtRedutor.Text = Left(TxtRedutor.Text, 5) + "-" + Right(Str(Calcular), 1)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub AjustarClassificacao()
        SQL = "SELECT * FROM ContPlano WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip + " AND Elementar=" + AspTip + "E" + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        While Not (TblCons.EOF)
             SQL = "UPDATE ContPlano SET " + Chr(13)
             SQL = SQL + " Classificacao = " + AspTip + Left(TblCons("Classificacao"), 6) + Left(TblCons("Redutor"), 5) + AspTip
             SQL = SQL + " WHERE"
             SQL = SQL + " Redutor = " + AspTip + TblCons("Redutor") + AspTip
             SQLExecutar (SQL)
             Comando.Execute
             TblCons.MoveNext
        Wend
End Sub
