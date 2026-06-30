VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Menu"
   ClientHeight    =   6675
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   12345
   Icon            =   "MdiForm1.frx":0000
   LinkTopic       =   "MDIForm1"
   ScrollBars      =   0   'False
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   6300
      Width           =   12345
      _ExtentX        =   21775
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   7445
            MinWidth        =   6175
            Picture         =   "MdiForm1.frx":08CA
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   794
            MinWidth        =   794
            Object.ToolTipText     =   "Formulário Aberto"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5644
            MinWidth        =   5644
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   4410
            MinWidth        =   4410
            Text            =   "Linner Informática Ltda."
            TextSave        =   "Linner Informática Ltda."
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "04/01/2024"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1058
            MinWidth        =   1058
            TextSave        =   "11:23"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox FraCmd 
      Align           =   1  'Align Top
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   12285
      TabIndex        =   4
      Top             =   0
      Width           =   12345
      Begin VB.PictureBox Picture1 
         Height          =   165
         Left            =   10800
         ScaleHeight     =   105
         ScaleWidth      =   75
         TabIndex        =   10
         Top             =   390
         Visible         =   0   'False
         Width           =   135
      End
      Begin Threed.SSCommand CmdLivro 
         Height          =   510
         Left            =   1050
         TabIndex        =   8
         ToolTipText     =   "Livros Fiscais"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   900
         _StockProps     =   78
         BevelWidth      =   0
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":1066
      End
      Begin Threed.SSCommand CmdContabil 
         Height          =   510
         Left            =   540
         TabIndex        =   7
         ToolTipText     =   "Contabilidade Geral"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   900
         _StockProps     =   78
         BevelWidth      =   0
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":1380
      End
      Begin Threed.SSCommand CmdSair 
         Height          =   525
         Left            =   11370
         TabIndex        =   3
         ToolTipText     =   "Abandonar o Sistema"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   926
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":169A
      End
      Begin Threed.SSCommand CmdSobre 
         Height          =   525
         Left            =   9180
         TabIndex        =   2
         ToolTipText     =   "Informações Sobre o Sistema"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   926
         _StockProps     =   78
         Picture         =   "MdiForm1.frx":19B4
      End
      Begin Threed.SSCommand CmdWorkEmp 
         Height          =   525
         Left            =   7740
         TabIndex        =   0
         ToolTipText     =   "Data e Empresa de Serviço"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   926
         _StockProps     =   78
         BevelWidth      =   1
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":1CCE
      End
      Begin Threed.SSCommand CmdCaf 
         Height          =   510
         Left            =   0
         TabIndex        =   1
         ToolTipText     =   "Controle Ativo Fixo"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   900
         _StockProps     =   78
         BevelWidth      =   0
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":1FE8
      End
      Begin Threed.SSCommand CmdSped 
         Height          =   510
         Left            =   1560
         TabIndex        =   11
         ToolTipText     =   "Sped"
         Top             =   0
         Width           =   525
         _Version        =   65536
         _ExtentX        =   926
         _ExtentY        =   900
         _StockProps     =   78
         BevelWidth      =   0
         AutoSize        =   1
         Picture         =   "MdiForm1.frx":2302
      End
      Begin VB.Label LblLinner 
         Alignment       =   2  'Center
         Caption         =   "02/08/2022 16:54:39"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000040C0&
         Height          =   285
         Left            =   8430
         TabIndex        =   12
         Top             =   150
         Width           =   615
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   9780
         Picture         =   "MdiForm1.frx":2BDC
         Top             =   30
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label LblFpgPeriodo 
         AutoSize        =   -1  'True
         Caption         =   "LblFpgPeriodo"
         Height          =   195
         Left            =   10080
         TabIndex        =   9
         Top             =   360
         Visible         =   0   'False
         Width           =   1020
      End
      Begin VB.Image ImgNao 
         Height          =   480
         Left            =   11940
         Picture         =   "MdiForm1.frx":34A6
         Top             =   330
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         Caption         =   "01/01/01"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   9840
         TabIndex        =   6
         Top             =   120
         Width           =   1335
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   0
         Picture         =   "MdiForm1.frx":38E8
         Top             =   0
         Visible         =   0   'False
         Width           =   480
      End
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   0
      Top             =   5880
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
   Begin VB.Menu MnuArq 
      Caption         =   "&Arquivo"
      Begin VB.Menu MnuAcesso 
         Caption         =   "&Acessos"
         Begin VB.Menu MnuAtualizarVersao 
            Caption         =   "&Atualizar Versão"
         End
         Begin VB.Menu MnuUsuario 
            Caption         =   "&Usuários"
         End
      End
      Begin VB.Menu L0000 
         Caption         =   "-"
      End
      Begin VB.Menu MnuSair 
         Caption         =   "&Sair"
      End
   End
   Begin VB.Menu MnuSis 
      Caption         =   "&Sistemas"
      Begin VB.Menu MnuCaf 
         Caption         =   "&Ativo Fixo/Patrimônio"
      End
      Begin VB.Menu MnuContabil 
         Caption         =   "&Contabilidade"
      End
      Begin VB.Menu MnuLivro 
         Caption         =   "&Livros Físcais"
      End
      Begin VB.Menu MnuSped 
         Caption         =   "&Sped"
      End
   End
   Begin VB.Menu MnuOpe 
      Caption         =   "&Operacionais"
      Begin VB.Menu MnuNovaSenha 
         Caption         =   "&Alterar Senha do Sistema"
      End
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Ativar As String
Dim Atualizacao As Boolean
Dim Caminho As String
Dim CaminhoSelecao As String
Dim ItemSelecionado As String
Dim Titulo As String
Dim MaquinaConect As String
Private Sub MDIForm_Load()
    '*****************************************************************************************************************************
    VersionPro = "10.02.12"
    '*****************************************************************************************************************************
    AtivarMdi
    '*****************************************************************************************************************************
    Picture1.Visible = False
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Show: DoEvents
    '*****************************************************************************************************************************
    ServerOk = "OK"
    '*****************************************************************************************************************************
    Atualizacao = False
    '*****************************************************************************************************************************
    If TblWorkEmp.EOF Then
        SQL = "INSERT INTO T" + UsuarioCodigo + "_WorkEmp" + "(Empresa,Data,Fantasia)"
        SQL = SQL + " VALUES( "
        SQL = SQL + AspTip + "01" + AspTip + ", "
        SQL = SQL + " TRUNC(SYSDATE) " + ", "
        SQL = SQL + AspTip + "LINNER" + AspTip + ") "
        AbreTabela.SqlSELECT (SQL)
        SQL = "SELECT * FROM T" + UsuarioCodigo + "_WorkEmp"
        Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
        StatusBar1.Panels(3) = "01 - EMPRESA 01 - " + CStr(TblWorkEmp("Data"))
    End If
    '********************************************************************************************************************
    If EmpresaFixa <> "00" Then
        SQL = "SELECT Fantasia FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaFixa)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Fantasia = TblCons("Fantasia")
        Set TblCons = Nothing
        SQL = " UPDATE T" + UsuarioCodigo + "_WorkEmp" + " SET "
        SQL = SQL + " Empresa = " + MSqlStr(EmpresaFixa) + ","
        SQL = SQL + " Fantasia = " + MSqlStr(Fantasia)
        AbreTabela.SqlSELECT (SQL)
    End If
    '********************************************************************************************************************
    SQL = "SELECT * FROM T" + UsuarioCodigo + "_WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
    StatusBar1.Panels(3) = "01 - EMPRESA 01 - " + CStr(TblWorkEmp("Data"))
    '********************************************************************************************************************
    VerificaVersao
    On Error Resume Next
    LblData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YY")
    StatusBar1.Panels(3) = CStr(TblWorkEmp("Empresa")) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(TblWorkEmp("Data"))
    ArqC = UCase("C:\Integrado\" + CaminhoOracle + "\Menu.Exe")
    '********************************************************************************************************************
    If ArquivExiste("F:\Integrado\Servico\LogoOra.jpg") Then
        MDIForm1.Picture = LoadPicture("F:\Integrado\Servico\LogoOra.jpg")
    Else
        MsgBox "VERIFIQUE A FALTA DO ARQUIVO" + Chr(13) + Chr(13) + UCase("F:\Integrado\Servico\LogoOra.jpg"), vbInformation, "Atenção"
    End If
    '********************************************************************************************************************
    On Error GoTo 0
    Ativar = "Sair"
    Sair = False
    Screen.MousePointer = 0
    ServicoLoja = ServicoLoja + MNull(TblWorkEmp("Empresa"))
    '**************************************************************************************
    CmdWorkEmp.SetFocus
End Sub
Private Sub VerificaVersaoF()
    Dim Fso As New FileSystemObject
    Dim DescArq As File
    Dim Modulo(1 To 5) As String
    Dim DataF As Date
    Dim DataC As Date
    Dim DirF As String
    Dim DirC As String
    Dim Cont As Long
    Dim AtualizaMenu As Integer
    '************************************************************************************
    Screen.MousePointer = vbHourglass
    DirF = UCase("F:\Integrado\")
    DirC = UCase("C:\Integrado\")
    '************************************************************************************
    Modulo(1) = UCase("Menu")
    Modulo(2) = UCase("Caf")
    Modulo(3) = UCase("Sped")
    Modulo(4) = UCase("Contabil")
    Modulo(5) = UCase("Livro")
    '************************************************************************************
    Open "C:\Linner\Sto1.Bat" For Output As #1
    '************************************************************************************
    For A = 1 To 5
        If ArquivExiste(DirF + CaminhoOracle + "\" + Modulo(A) + ".Exe") Then
            If ArquivExiste(DirC + CaminhoOracle + "\" + Modulo(A) + ".Exe") Then
               Set DescArq = Fso.GetFile(DirF + CaminhoOracle + "\" + Modulo(A) + ".Exe")
               DataF = DescArq.DateLastModified
               Set DescArq = Fso.GetFile(DirC + CaminhoOracle + "\" + Modulo(A) + ".Exe")
               DataC = DescArq.DateLastModified
               If DataF > DataC Then
                   If (Modulo(A) <> "MENU") Then
                      Print #1, UCase("COPY " + DirF + CaminhoOracle + "\" + Modulo(A) + ".Exe " + DirC + CaminhoOracle + "\" + Modulo(A) + ".Exe")
                      Cont = Cont + 1000
                   Else
                      AtualizaMenu = 1
                   End If
               End If
            Else
                If (Modulo(A) <> "MENU") Then
                    Print #1, UCase("COPY " + DirF + CaminhoOracle + "\" + Modulo(A) + ".Exe " + DirC + CaminhoOracle + "\" + Modulo(A) + ".Exe")
                    Cont = Cont + 1000
                Else
                    AtualizaMenu = 1
                End If
            End If
        End If
    Next A
    Close #1
    If (Cont > 0) Then
        RetVal = Shell("C:\Linner\Sto1.Bat", vbHide)
        Sleep (Cont)
        MsgBox "Atualizado os executaveis com sucesso!", vbInformation, "Atenção ! ! !"
    End If
    Screen.MousePointer = 0
    '********************************************************************
    If (AtualizaMenu = 1) Then
        Ms = MCenterSt("ATENÇÃO " + UsuarioOracle, 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("Para Atualizar o Menu ", 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("Localize pelo EXPLORER o arquivo", 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt(UCase("       C:\Atualiza.Bat"), 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("e execute-o com um duplo click", 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("       Obrigado !!!", 50)
        MsgBox UCase(Ms), vbExclamation, "Atenção ! ! !"
        '**********************************************************************************
        Arq = "C:\Atualiza.Bat"
        Open Arq For Output As #1
        Print #1, UCase("CLS")
        Print #1, UCase("C: ")
        Print #1, UCase("CD \")
        Print #1, UCase("MD Integrado")
        Print #1, UCase("CD Integrado")
        Print #1, UCase("MD " + CaminhoOracle)
        Print #1, UCase("CLS")
        Print #1, UCase("C: ")
        Print #1, UCase("CD \")
        Print #1, UCase("CD Integrado")
        Print #1, UCase("COPY F:\INTEGRADO\" + CaminhoOracle + "\Menu.Exe C:\INTEGRADO\" + CaminhoOracle + "\Menu.Exe")
        '**********************************************************************************
        End
    End If
End Sub
Public Function VerificaLiberacao() As Boolean
    SQL = " Select Count(*) As Qtd From SenhaLiberacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) > 0 Then
        VerificaLiberacao = True
    Else
        VerificaLiberacao = False
    End If
    Set TblCons = Nothing
End Function
Private Sub MnuNovaSenha_Click()
1000
    NovaSenha = InputBox("USUARIO : " + UsuarioOracle + Chr(13) + Chr(13) + Chr(13) + Chr(13) + Chr(13) + "Nova Senha para o proximo Acesso :", "ALTERAÇÃO DA SENHA PARA BANCO DE DADOS ...", "", MDIForm1.Width / 2 - 3000, MDIForm1.Height / 2)
    If InStr(NovaSenha, "/") <> 0 _
    Or InStr(NovaSenha, "'") <> 0 _
    Or InStr(NovaSenha, "@") <> 0 _
    Or InStr(NovaSenha, "?") <> 0 _
    Or InStr(NovaSenha, ":") <> 0 _
    Or InStr(NovaSenha, ";") <> 0 _
    Or InStr(NovaSenha, ",") <> 0 _
    Or InStr(NovaSenha, Chr(34)) <> 0 _
    Then
        MsgBox "Não poderá conter caracteres" + Chr(13) + Chr(13) + "               " + Chr(34) + " : / @ , ? ' ;", , "Atenção !!!"
        GoTo 1000
    End If
    If NovaSenha <> "" Then
        NovaSenha = UCase(NovaSenha)
        SQL = "ALTER USER " + Chr(34) + UsuarioOracle + Chr(34)
        SQL = SQL + " IDENTIFIED BY " + Chr(34) + NovaSenha + Chr(34)
        AbreTabela.SqlSELECT (SQL)
        End
    End If
End Sub
Private Sub MnuAtualizaLicenca_Click()
    FrmAtualizaLicenca.Show
End Sub
Sub Picture1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = MDIForm1.Caption
    StatusBar1.Panels(1).Picture = Image1.Picture
    StatusBar1.Panels(2).Picture = Image2.Picture
End Sub
Private Sub MDIForm_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = MDIForm1.Caption
    StatusBar1.Panels(1).Picture = Image1.Picture
    StatusBar1.Panels(2).Picture = Image2.Picture
End Sub
Private Sub MDIForm_Resize()
    CmdSair.Left = MDIForm1.Width - 700
End Sub
Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Atualizacao = True Then Exit Sub
    If Ativar = "Sair" Then
        MsgSair = MsgBox("Deseja realmente abandonar a aplicação ?", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
        If MsgSair = vbYes Then
            Cancel = False
        Else
            Cancel = True
        End If
    End If
End Sub
'*********************************************************************************************************************************
'************************************************** CHAMADAS DE PROGRAMAS ********************************************************
'*********************************************************************************************************************************
Private Sub CmdWorkEmp_Click()
    FrmMnuWorkEmp.Show
End Sub
Private Sub CmdWorkEmp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Data e Empresa de Serviço"
    StatusBar1.Panels(1).Picture = CmdWorkEmp.Picture
End Sub
Private Sub MnuSair_Click()
    Ativar = "Sair"
    Unload Me
End Sub
Private Sub CmdSair_Click()
    Ativar = "Sair"
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Abandonar o Sistema"
    StatusBar1.Panels(1).Picture = CmdSair.Picture
End Sub
'*********************************************************************************************************************************
Private Sub MnuAtualizarVersao_Click()
    FrmMnuAtualizarVersao.Show
End Sub
'*********************************************************************************************************************************
Private Sub MnuUsuario_Click()
    FrmMnuUsuario.Show
End Sub
'*********************************************************************************************************************************
Private Sub MnuVinculo_Click()
    FrmMnuVinculo.Show
End Sub
'*********************************************************************************************************************************
Private Sub MnuSenha_Click()
    FrmMnuSenha.Show
End Sub
'*********************************************************************************************************************************
'************************************* SISTEMAS **********************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub MnuCaf_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Caf.Exe"
    Unload Me
End Sub
Private Sub CmdCaf_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Caf.Exe"
    Unload Me
End Sub
Private Sub CmdCaf_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Controle de Ativo Fixo"
    StatusBar1.Panels(1).Picture = CmdCaf.Picture
End Sub
'*********************************************************************************************************************************
Private Sub MnuContabil_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Contabil.Exe"
    Unload Me
End Sub
Private Sub CmdContabil_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Contabil.Exe"
    Unload Me
End Sub
Private Sub CmdContabil_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Contabilidade Geral"
    StatusBar1.Panels(1).Picture = CmdContabil.Picture
End Sub
'*********************************************************************************************************************************
Private Sub MnuLivro_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Livro.Exe"
    Unload Me
End Sub
Private Sub CmdLivro_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Livro.Exe"
    Unload Me
End Sub
Private Sub CmdLivro_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Livro Fiscais"
    StatusBar1.Panels(1).Picture = CmdLivro.Picture
End Sub
'*********************************************************************************************************************************
Private Sub MnuSped_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Sped.Exe"
    Unload Me
End Sub
Private Sub CmdSped_Click()
    Ativar = "C:\Integrado\" + CaminhoOracle + "\Sped.Exe"
    Unload Me
End Sub
Private Sub CmdSped_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    StatusBar1.Panels(1) = "Seleciona Sped"
    StatusBar1.Panels(1).Picture = CmdSped.Picture
End Sub
Private Sub VerificaVersao()
    On Error Resume Next
    FrmSenha.Hide
    AnalisaPasta ("F:\Integrado\" + CaminhoOracle + "\")
End Sub
Private Sub AnalisaPasta(Diretorio As String)
    If ArquivExiste("D:\Programas_VB\Integrado\Geral\Menu\Menu.vbp") Then Exit Sub
    '************************************************************************************************************
    If UsuarioBanco = "PG" Then Exit Sub
    '************************************************************************************************************
    CmdAtualiza.Picture = ImgOk
    '************************************************************************************************************
    Dim PastasSistema As New FileSystemObject
    Dim BuscaPasta, SubPastas, Pasta As Folder
    Set BuscaPasta = PastasSistema.GetFolder(Diretorio)
    Set SubPastas = BuscaPasta.SubFolders
    '****************************************************************************************************************************
    SQL = " SELECT  TRIM(UPPER(Machine))"
    SQL = SQL + " FROM "
    SQL = SQL + " v$session "
    SQL = SQL + " WHERE "
    SQL = SQL + " AudSid=UserEnv('Sessionid')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MaquinaConect = ""
    For A = 1 To Len(TblCons(0))
        If Mid(TblCons(0), A, 1) >= " " And Mid(TblCons(0), A, 1) < "z" Then
            MaquinaConect = MaquinaConect + Mid(TblCons(0), A, 1)
        End If
    Next A
    UsuarioMachine = MaquinaConect
    Set TblCons = Nothing
    '****************************************************************************************************************************
    For Each Pasta In SubPastas
        Caminho = UCase(Pasta.Path)
        Programa = ""
        For A = Len(Caminho) To 1 Step -1
            If Mid(Caminho, A, 1) = "\" Then Exit For
            Programa = Mid(Caminho, A, 1) + Programa
        Next A
        If (Programa = "RPT" Or Programa = "TMP") Then
            ArqC = UCase("C:\Integrado\" + CaminhoOracle + "\" + Programa + "\" + Programa + ".Exe")
            ArqF = UCase("F:\Integrado\" + CaminhoOracle + "\" + Programa + "\" + Programa + ".Exe")
        Else
            ArqC = UCase("C:\Integrado\" + CaminhoOracle + "\" + Programa + ".Exe")
            ArqF = UCase("F:\Integrado\" + CaminhoOracle + "\" + Programa + ".Exe")
        End If
        If ArquivExiste(ArqC) And ArquivExiste(ArqF) Then
           If FileDateTime(ArqC) = FileDateTime(ArqF) Then GoTo 950
        End If
        
        If ArquivExiste(ArqF) Then
            SQL = "SELECT * FROM MnuAtualiza "
            SQL = SQL + " WHERE "
            SQL = SQL + " Sistema  = " + AspTip + Programa + AspTip
            SQL = SQL + " AND"
            SQL = SQL + " Maquina  = " + AspTip + MaquinaConect + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
100
                If UCase(Programa) = UCase("Menu") Then
                    CmdAtualiza.Picture = ImgNao
                    '************************************************************************************************************
                    MsgBox UCase("ATUALIZE O Programa" + Chr(13) + Chr(13) + "       MENU.EXE " + Chr(13) + Chr(13) + "  PELO   SEMAFORO" + Chr(13) + Chr(13) + "     OBRIGADO !!!"), vbExclamation, "Atenção ! ! !"
                    '************************************************************************************************************
                    CmdAtualiza.Picture = ImgNao
                    '************************************************************************************************************
                  Else
                    '************************************************************************************************************
                    MsgBox UCase("Atualizando o Programa") + Chr(13) + Chr(13) + MCenterSt(Programa + " ...", 30), vbInformation, "Atenção ! ! !"
                        For Tentativa = 1 To 3
                            '************************************************************************************************************
                            'PARA GASTAR TEMPO
                            '************************************************************************************************************
                            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TEMPO"
                            AbreTabela.SqlSELECT (SQL)
                            '************************************************************************************************************
                            SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_TEMPO"
                            SQL = SQL + " AS SELECT  * FROM CadEmpresa ORDER BY Nome"
                            AbreTabela.SqlSELECT (SQL)
                            '************************************************************************************************************
                            SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_TEMPO"
                            AbreTabela.SqlSELECT (SQL)
                        Next Tentativa
                        '************************************************************************************************************
                        If ArquivExiste(ArqC) Then
                        On Error GoTo 1500
500
                        Kill ArqC
                        On Error GoTo 0
                    End If
                    '************************************************************************************************************
                    If ArquivExiste(ArqC) Then
                        MsgBox "Arquivo  :  " + Programa + Chr(13) + Chr(13) + "Em Uso ou Aberto !!!", vbCritical, "Atenção ! ! !"
                        GoTo 100
                    End If
                    On Error Resume Next
                    ChDir "C:"
                    ChDir "C:\"
                    MkDir "C:\Integrado"
                    ChDir "C:\Integrado"
                    MkDir "C:\Integrado\" + Left(CaminhoOracle, 1) + LCase(Mid(CaminhoOracle, 2))
                    ChDir "C:\Integrado\" + Left(CaminhoOracle, 1) + LCase(Mid(CaminhoOracle, 2))
                    MkDir "C:\Integrado\" + Left(CaminhoOracle, 1) + LCase(Mid(CaminhoOracle, 2)) + "\" + Left(Programa, 1) + LCase(Mid(Programa, 2))
                    On Error GoTo 1000
900
                    FileCopy ArqF, ArqC
                    If Not (ArquivExiste(ArqC)) Then
                        MsgBox "Arquivo : " + Programa + Chr(13) + Chr(13) + "Não Copiou  !!!", vbCritical, "Atenção ! ! !"
                        GoTo 100
                    End If
                    If UCase(Programa) <> UCase("Menu") Then
                         SQL = "INSERT INTO MnuAtualiza(Sistema,Maquina)"
                         SQL = SQL + " VALUES ("
                         SQL = SQL + AspTip + Programa + AspTip + ","
                         SQL = SQL + AspTip + MaquinaConect + AspTip + ")"
                         AbreTabela.SqlSELECT (SQL)
                     End If
                End If
            End If
            Set TblCons = Nothing
        End If
950
    Next
    Exit Sub
1000
    Ms = UCase(Programa + ".EXE Não Copiou  !!!" + Chr(13) + Chr(13) + "Provavelmente Bloqueado pela Rede" + Chr(13) + "ou Aberto por Outro Terminal ..." + Chr(13) + Chr(13) + Chr(13) + "SE O PROBLEMA PERSISTIR FAÇA [LOGOFF] ...")
    Ms = Ms + Chr(13) + Chr(13) + Chr(13) + "DESEJA TENTAR MAIS UMA VEZ  ????"
    Msg = MsgBox(Ms, vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then Resume 900
    End
1500
    Ms = UCase(Programa + ".EXE Não Copiou  !!!" + Chr(13) + Chr(13) + "Provavelmente Bloqueado pela Estação" + Chr(13) + "ou Aberto em  Outra Janela ..." + Chr(13) + Chr(13) + Chr(13) + "SE O PROBLEMA PERSISTIR FAÇA [LOGOFF] ...")
    Ms = Ms + Chr(13) + Chr(13) + Chr(13) + "DESEJA TENTAR MAIS UMA VEZ  ????"
    Msg = MsgBox(Ms, vbExclamation + vbYesNo, "Atenção!")
    If Msg = vbYes Then Resume 500
    Resume 950
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        SQL = " SELECT TABLEName " + Chr(13)
        SQL = SQL + " FROM   Pg_CataLog.Pg_TABLES" + Chr(13)
        SQL = SQL + " WHERE UPPER (TABLEName) LIKE " + MSqlStr("T" + UsuarioCodigo + "%") + Chr(13)
        SQL = SQL + " AND   TABLEName NOT LIKE '%WORKEMP%'" + Chr(13)
        SQL = SQL + " ORDER BY TABLEName" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                '*****************************************************************************************************************
                Me.Caption = "Eliminando Tabela " + TblCons("TABLEName")
                '*****************************************************************************************************************
                SQL = " DROP TABLE " + TblCons("TABLEName")
                AbreTabela.SqlSELECT (SQL)
                '*****************************************************************************************************************
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
    End If
    If UsuarioBanco = "ORACLE" Then
        '*************************************************************************************************************************
        SQL = " SELECT USER||'.'||TABLE_NAME AS Tabela" + Chr(13)
        SQL = SQL + " FROM USER_TABLES" + Chr(13)
        SQL = SQL + " WHERE  TABLE_NAME LIKE " + MSqlStr("T" + UsuarioCodigo + "%") + Chr(13)
        SQL = SQL + " AND    TABLE_NAME NOT LIKE '%WORKEMP%'" + Chr(13)
        SQL = SQL + " ORDER BY USER||'.'||TABLE_NAME" + Chr(13)
        Set TblPSqlTab = AbreTabela.SqlSELECT(SQL)
        If Not (TblPSqlTab.EOF) Then
            TblPSqlTab.MoveFirst
            While Not (TblPSqlTab.EOF)
                Tabela = TblPSqlTab("Tabela")
                '*****************************************************************************************************************
                Me.Caption = "Eliminando Tabela " + TblPSqlTab("Tabela")
                '*****************************************************************************************************************
                PSql = "DROP TABLE " + Tabela
                AbreTabela.SqlSELECT (PSql)
                '*****************************************************************************************************************
                TblPSqlTab.MoveNext
            Wend
        End If
        Set TblPSqlTab = Nothing
    End If
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    ServerOk = ""
    '***************
    If Atualizacao = True Then End
    On Error Resume Next
    Arquivo.Close
    Set Arquivo = Nothing
    ArquivoWorkEmp.Close
    Set ArquivoWorkEmp = Nothing
    ArquivoCepPadrao.Close
    Set ArquivoCepPadrao = Nothing
    Set TblCons = Nothing
    Set TblCadEmpresa = Nothing
    If Ativar = "Sair" Then
        If ArquivExiste("C:\LINNER\Libera.Sen") Then Kill "C:\LINNER\Libera.Sen"
        Exit Sub
    Else
        Open "C:\LINNER\Libera.Sen" For Output As 1
        Print #1, UsuarioOracle
        Print #1, SenhaOracle
        Print #1, ServicoOracle
        Print #1, UsuarioSenha
        Print #1, UsuarioLinner
        Close #1
        Arq = Ativar
        RetVal = Shell(Arq, vbMaximizedFocus)
        Exit Sub
    End If
1000
    End
End Sub




