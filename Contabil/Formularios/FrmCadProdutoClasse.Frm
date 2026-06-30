VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadProdutoClasse 
   Caption         =   "Cadastro de Classes de Produtos"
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
   Icon            =   "FrmCadProdutoClasse.frx":0000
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
      Begin VB.TextBox TxtTmOu 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1800
         MaxLength       =   3
         TabIndex        =   15
         ToolTipText     =   "Informe o tipo de movimento vinculado para despesas quando utilizado para consumo próprio "
         Top             =   3000
         Width           =   500
      End
      Begin VB.TextBox TxtTmIs 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1800
         MaxLength       =   3
         TabIndex        =   12
         ToolTipText     =   "Informe o tipo de movimento vinculado para despesas quando utilizado para consumo próprio "
         Top             =   2600
         Width           =   500
      End
      Begin VB.TextBox TxtTmTr 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1800
         MaxLength       =   3
         TabIndex        =   9
         ToolTipText     =   "Informe o tipo de movimento vinculado para despesas quando utilizado para consumo próprio "
         Top             =   2200
         Width           =   500
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1800
         MaxLength       =   5
         TabIndex        =   2
         Top             =   1000
         Width           =   600
      End
      Begin VB.TextBox TxtEspecie 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   1
         TabIndex        =   4
         Top             =   1400
         Width           =   450
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   7
         Top             =   1800
         Width           =   6010
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   17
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
         TabIndex        =   18
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoClasse.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   19
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoClasse.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   20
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
         TabIndex        =   21
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoClasse.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   22
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadProdutoClasse.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   23
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadProdutoClasse.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   24
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptEspecie 
         Caption         =   "Especie"
         Height          =   195
         Left            =   7360
         TabIndex        =   25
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
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadProdutoClasse.frx":43E0
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label LblTmOuDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2300
         TabIndex        =   16
         Top             =   3000
         Width           =   5505
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Mov.Outros"
         Height          =   210
         Left            =   195
         TabIndex        =   14
         Top             =   3000
         Width           =   1185
      End
      Begin VB.Label LblTmIsDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2300
         TabIndex        =   13
         Top             =   2600
         Width           =   5505
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Mov.Isento:"
         Height          =   210
         Left            =   195
         TabIndex        =   11
         Top             =   2595
         Width           =   1170
      End
      Begin VB.Label LblTmTrDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2300
         TabIndex        =   10
         Top             =   2200
         Width           =   5505
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Mov.Tributado :"
         Height          =   210
         Left            =   195
         TabIndex        =   8
         Top             =   2205
         Width           =   1455
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   200
         TabIndex        =   1
         Top             =   1000
         Width           =   585
      End
      Begin VB.Label LblEspecie 
         AutoSize        =   -1  'True
         Caption         =   "&Espécie :"
         Height          =   210
         Left            =   200
         TabIndex        =   3
         Top             =   1400
         Width           =   660
      End
      Begin VB.Label LblEspecieDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2250
         TabIndex        =   5
         Top             =   1400
         Width           =   5565
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   200
         TabIndex        =   6
         Top             =   1800
         Width           =   495
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   26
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
Attribute VB_Name = "FrmCadProdutoClasse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCadProdutoClasse As Recordset
Dim TblCadProdutoClasseAux As Recordset
Dim Codigo As String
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
    OptCodigo.Visible = False
    OptEspecie.Visible = False
    OptCodigo.Value = False
    OptEspecie.Value = False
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
    TxtCodigo.Enabled = True
    TxtEspecie.Enabled = True
    TxtNome.Enabled = True
    TxtTmTr.Enabled = True
    TxtTmIs.Enabled = True
    TxtTmOu.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEspecie.Enabled = False
    TxtNome.Enabled = False
    TxtTmTr.Enabled = False
    TxtTmIs.Enabled = False
    TxtTmOu.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadProdutoClasse WHERE Codigo = " + AspTip + TblCadProdutoClasse("Codigo") + AspTip
    Set TblCadProdutoClasseAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadProdutoClasseAux("Codigo"))) Then TxtCodigo = Trim(TblCadProdutoClasseAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCadProdutoClasseAux("Especie"))) Then TxtEspecie = Trim(TblCadProdutoClasseAux("Especie")) Else TxtEspecie = ""
    If Not (IsNull(TblCadProdutoClasseAux("Nome"))) Then TxtNome = Trim(TblCadProdutoClasseAux("Nome")) Else TxtNome = ""
    
    If Not (IsNull(TblCadProdutoClasseAux("TmTr"))) Then TxtTmTr = Trim(TblCadProdutoClasseAux("TmTr")) Else TxtTmTr = ""
    If Not (IsNull(TblCadProdutoClasseAux("TmIs"))) Then TxtTmIs = Trim(TblCadProdutoClasseAux("TmIs")) Else TxtTmIs = ""
    If Not (IsNull(TblCadProdutoClasseAux("TmOu"))) Then TxtTmOu = Trim(TblCadProdutoClasseAux("TmOu")) Else TxtTmOu = ""

    TxtEspecie = Left(TxtCodigo, 1)
    DescricaoEspecie
    DescricaoTmTr
    DescricaoTmIs
    DescricaoTmOu
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Especie": CpoTxt(NCpo) = TxtEspecie: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TmTr": CpoTxt(NCpo) = TxtTmTr: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TmIs": CpoTxt(NCpo) = TxtTmIs: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "TmOu": CpoTxt(NCpo) = TxtTmOu: CpoMas(NCpo) = "###"
    
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadProdutoClasse WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        SQL = " SELECT Max(Codigo) FROM CadProdutoClasse"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxCodigo = 0
        If Not (TblCons.EOF) Then MaxCodigo = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CadProdutoClasse WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtCodigo) < Val(MaxCodigo) Then TxtCodigo = MaxCodigo
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "#####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            CpoTxt(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadProdutoClasse(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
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
                    CpoDad = MSqlStr(CpoTxt(A))
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )"
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadProdutoClasse SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = MSqlStr(Trim(CpoTxt(A)))
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                End If
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = NULL"
                End If
            End If
        Next A
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtEspecie = ""
    TxtNome = ""
    TxtTmTr = ""
    TxtTmIs = ""
    TxtTmOu = ""
    LblEspecieDescricao.Caption = ""
    LblTmTrDescricao.Caption = ""
    LblTmIsDescricao.Caption = ""
    LblTmOuDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtEspecie = "" Then TxtEspecie.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtTmTr = "" Then TxtTmTr.SetFocus: Exit Sub
    If TxtTmIs = "" Then TxtTmIs = "000"
    If TxtTmOu = "" Then TxtTmOu = "000"
    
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
        OptCodigo.Visible = True
        OptEspecie.Visible = True
        Navega.Visible = True
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadProdutoClasse.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de CadProdutoClasse"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadProdutoClasse.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadProdutoClasse Where Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadProdutoClasse = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadProdutoClasse.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    OptCodigo_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCadProdutoClasse.MoveFirst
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
    On Error Resume Next
    If TblCadProdutoClasse.BOF Then Exit Sub
    TblCadProdutoClasse.MovePrevious
    If TblCadProdutoClasse.BOF Then Exit Sub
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
    On Error Resume Next
    If TblCadProdutoClasse.EOF Then Exit Sub
    TblCadProdutoClasse.MoveNext
    If TblCadProdutoClasse.EOF Then Exit Sub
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
    TblCadProdutoClasse.MoveLast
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
    Navega.SelStart = TblCadProdutoClasse.AbsolutePosition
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
    TblCadProdutoClasse.MoveFirst
    TblCadProdutoClasse.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM CadProdutoClasse"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProdutoClasse ORDER BY Codigo"
    Set TblCadProdutoClasse = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoClasse.MoveFirst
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
Private Sub OptEspecie_Click()
    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Navega.Min = 1
    SQL = " SELECT Count(*) FROM CadProdutoClasse"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProdutoClasse ORDER BY Especie"
    Set TblCadProdutoClasse = AbreTabela.SqlSELECT(SQL)
    TblCadProdutoClasse.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadProdutoClasse.Show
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Or TxtCodigo = "00000" Then
        TxtCodigo = ""
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    MascTip = "#####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If TxtCodigo = "00000" Then Exit Sub
    If MVal(TxtCodigo) < 10000 Then TxtCodigo.SetFocus: TxtEspecie = "": Exit Sub
    SQL = " SELECT Codigo FROM CadProdutoClasse Where Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadProdutoClasse = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadProdutoClasse.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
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
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtEspecie_GotFocus()
    If TxtCodigo = "" Or TxtCodigo = "00000" Then
        TxtCodigo = ""
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    TxtEspecie = Left(TxtCodigo, 1)
    MensStatusBar "[F1]-Grid"
    TxtEspecie.SelStart = 0
    TxtEspecie.SelLength = Len(TxtEspecie)
    TxtEspecie.BackColor = &H80000016
End Sub
Private Sub TxtEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEspecie = ""
        FocoPoint = True
        Set Foco = Me.TxtEspecie
        FrmGridEspecie.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("1") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEspecie_LostFocus()
    TxtEspecie.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEspecie) <> 0 Then
        MascTip = "#": MascCpo = TxtEspecie: Mascara: TxtEspecie = MascRet
        DescricaoEspecie
    End If
End Sub
Private Sub DescricaoEspecie()
    On Error Resume Next
    SQL = " SELECT * FROM CadProdutoEspecie WHERE CODIGO = " + AspTip + TxtEspecie + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEspecieDescricao.Caption = TblCons("Nome")
    Else
        LblEspecieDescricao.Caption = ""
        If TxtEspecie <> "" Then
            MsgBox "Especie Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtEspecie.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtTmTr_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTmTr.SelStart = 0
    TxtTmTr.SelLength = Len(TxtTmTr)
    TxtTmTr.BackColor = &H80000016
End Sub
Private Sub TxtTmTr_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTmTr = ""
        FocoPoint = True
        Set Foco = Me.TxtTmTr
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTmTr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTmTr_LostFocus()
    TxtTmTr.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTmTr) <> 0 Then
        MascTip = "###": MascCpo = TxtTmTr: Mascara: TxtTmTr = MascRet
        DescricaoTmTr
    End If
End Sub
Private Sub DescricaoTmTr()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE CODIGO = " + AspTip + TxtTmTr + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTmTrDescricao.Caption = TblCons("Nome")
    Else
        LblTmTrDescricao.Caption = ""
        If TxtTmTr <> "" Then
            MsgBox "TmTr Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTmTr.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTmIs_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTmIs.SelStart = 0
    TxtTmIs.SelLength = Len(TxtTmIs)
    TxtTmIs.BackColor = &H80000016
End Sub
Private Sub TxtTmIs_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTmIs = ""
        FocoPoint = True
        Set Foco = Me.TxtTmIs
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTmIs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTmIs_LostFocus()
    TxtTmIs.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTmIs) <> 0 Then
        MascTip = "###": MascCpo = TxtTmIs: Mascara: TxtTmIs = MascRet
        DescricaoTmIs
    End If
End Sub
Private Sub DescricaoTmIs()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE CODIGO = " + AspTip + TxtTmIs + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTmIsDescricao.Caption = TblCons("Nome")
    Else
        LblTmIsDescricao.Caption = ""
        If TxtTmIs <> "" Then
            MsgBox "TmIs Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTmIs.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTmOu_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTmOu.SelStart = 0
    TxtTmOu.SelLength = Len(TxtTmOu)
    TxtTmOu.BackColor = &H80000016
End Sub
Private Sub TxtTmOu_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTmOu = ""
        FocoPoint = True
        Set Foco = Me.TxtTmOu
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTmOu_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTmOu_LostFocus()
    TxtTmOu.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTmOu) <> 0 Then
        MascTip = "###": MascCpo = TxtTmOu: Mascara: TxtTmOu = MascRet
        DescricaoTmOu
    End If
End Sub
Private Sub DescricaoTmOu()
    On Error Resume Next
    SQL = " SELECT * FROM CadTipoMovimento WHERE CODIGO = " + AspTip + TxtTmOu + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTmOuDescricao.Caption = TblCons("Nome")
    Else
        LblTmOuDescricao.Caption = ""
        If TxtTmOu <> "" Then
            MsgBox "TmOu Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTmOu.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
