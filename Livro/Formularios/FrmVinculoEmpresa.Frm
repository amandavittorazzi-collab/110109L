VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmVinculoEmpresa 
   Caption         =   "Cadastro de Vinculo de Empresas"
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
   Icon            =   "FrmVinculoEmpresa.frx":0000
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
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtLoja 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1530
         TabIndex        =   4
         Top             =   2280
         Width           =   900
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1530
         MaxLength       =   2
         TabIndex        =   2
         Top             =   1860
         Width           =   420
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7020
         TabIndex        =   6
         Top             =   2220
         Width           =   900
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   8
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
         TabIndex        =   9
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVinculoEmpresa.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   10
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVinculoEmpresa.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   11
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
         TabIndex        =   12
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVinculoEmpresa.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   13
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmVinculoEmpresa.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   14
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmVinculoEmpresa.frx":2052
      End
      Begin VB.OptionButton OptEmpresa 
         Caption         =   "Empresa"
         Height          =   315
         Left            =   7360
         TabIndex        =   15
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
         WindowShowSearchBtn=   -1  'True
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
               Picture         =   "FrmVinculoEmpresa.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmVinculoEmpresa.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   17
         ToolTipText     =   "Efetivar"
         Top             =   4440
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmVinculoEmpresa.frx":4A16
      End
      Begin VB.Label LblLoja 
         AutoSize        =   -1  'True
         Caption         =   "&Loja Superus :"
         Height          =   210
         Left            =   360
         TabIndex        =   3
         Top             =   2280
         Width           =   1050
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   360
         TabIndex        =   1
         Top             =   1860
         Width           =   585
      End
      Begin VB.Label LblEmpresa 
         AutoSize        =   -1  'True
         Caption         =   "&Número loja Superus :"
         Height          =   210
         Left            =   5280
         TabIndex        =   5
         Top             =   2280
         Width           =   1590
      End
      Begin VB.Label LblCodigoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2040
         TabIndex        =   7
         Top             =   1860
         Width           =   5895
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
         TabIndex        =   18
         Top             =   4770
         Width           =   10500
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   16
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
Attribute VB_Name = "FrmVinculoEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Opcao As String
Dim TblVinculoEmpresa As Recordset
Dim TblVinculoEmpresaAux As Recordset
Dim Codigo As String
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
    OptEmpresa.Visible = False
    OptEmpresa.Value = False
    Limpa_Campos
    Desativa_Campos
    SQL = " SELECT Count(*) FROM VinculoEmpresa"
    Set TblVinculoEmpresaAux = AbreTabela.SqlSELECT(SQL)
    If TblVinculoEmpresaAux(0) = 0 Then
         TlbOpcoes.Buttons(5).Visible = False
   Else
         TlbOpcoes.Buttons(5).Visible = True
    End If
    Set TblVinculoEmpresaAux = Nothing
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
    TxtCodigo.Enabled = True
    TxtLoja.Enabled = True
    TxtEmpresa.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtLoja.Enabled = False
    TxtEmpresa.Enabled = False
End Sub
Private Sub Ler_Tabela()
    If TblVinculoEmpresa.EOF Or TblVinculoEmpresa.BOF Then Exit Sub
    Limpa_Campos
    SQL = "SELECT * FROM VinculoEmpresa WHERE Codigo = " + MSqlStr(TblVinculoEmpresa("Codigo"))
    Set TblVinculoEmpresaAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblVinculoEmpresaAux("Codigo"))) Then TxtCodigo = Trim(TblVinculoEmpresaAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblVinculoEmpresaAux("Loja"))) Then TxtLoja = Trim(TblVinculoEmpresaAux("Loja")) Else TxtLoja = ""
    If Not (IsNull(TblVinculoEmpresaAux("Empresa"))) Then TxtEmpresa = Trim(TblVinculoEmpresaAux("Empresa")) Else TxtEmpresa = ""
    DescricaoCodigo
    Codigo = TxtCodigo
    DispLblNavegacao
End Sub
Private Sub DispLblNavegacao()
    If TxtCodigo <> "" Then
        LblNavegacao = TxtCodigo + " LOJA : " + CStr(TxtLoja) + "  EMPRESA : " + TxtEmpresa
        LblNavegacao.Visible = True
    End If
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Loja": CpoTxt(NCpo) = TxtLoja: CpoMas(NCpo) = "99999999"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "####"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = "DELETE VinculoEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
        On Error GoTo Integridade
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        GoTo ExitSub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "INSERT INTO VinculoEmpresa(" + Chr(13)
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
        SQL = "UPDATE VinculoEmpresa SET " + Chr(13)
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
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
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
    If TxtCodigo = "" Then Exit Sub
    FocoPoint = False
    TxtCodigo = ""
    TxtLoja = ""
    TxtEmpresa = ""
    LblCodigoDescricao.Caption = ""
    LblNavegacao.Visible = False
    LblNavegacao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
        '************************************************************************************************************************
        SQL = "     SELECT * FROM CADEMPRESA WHERE CODIGO = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            SQL = " SELECT Ve.Codigo AS Codigo_Ve,Ve.Loja AS Loja_Ve,Ve.Empresa AS NumeroLoja_Ve,L.Codigo,LPAD (L.NumeroLoja,4,'0') AS NumeroLoja FROM " + CaminhoSistemaTerceiros + ".Vi_Loja L" + Chr(13)
            SQL = SQL + " Left Join VinculoEmpresa Ve" + Chr(13)
            SQL = SQL + " ON (L.Codigo = Ve.Loja)" + Chr(13)
            SQL = SQL + " OR (LPAD (L.NumeroLoja,4,'0') = Ve.Empresa)" + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            TblCons.MoveFirst
            While Not (TblCons.EOF)
               If TxtLoja = TblCons("Codigo") Then
                    T = 1
               End If
               If TxtEmpresa = TblCons("NumeroLoja") Then
                    T2 = 1
               End If
               If TblCons("Loja_VE") = TxtLoja And TblCons("Codigo_VE") <> TxtCodigo Then
                    MsgBox "Loja Superus " + MSqlNum(TxtLoja) + " já possui vínculo com a empresa " + TblCons("Codigo_VE"), vbExclamation, "Atenção !!!"
                    TxtLoja.SetFocus: Exit Sub
               End If
               If TblCons("NumeroLoja_VE") = TxtEmpresa And TblCons("Codigo_VE") <> TxtCodigo Then
                    MsgBox "Número loja Superus " + MSqlNum(TxtEmpresa) + " já possui vínculo com a empresa " + TblCons("Codigo_VE"), vbExclamation, "Atenção !!!"
                    TxtEmpresa.SetFocus: Exit Sub
               End If
               TblCons.MoveNext
            Wend
            Set TblCons = Nothing
            If T = 0 Then
               MsgBox "Loja Superus " + MSqlNum(TxtLoja) + " inválido.", vbExclamation, "Atenção !!!"
               TxtLoja.SetFocus: Exit Sub
            End If
            If T2 = 0 Then
               MsgBox "Número loja Superus " + MSqlNum(TxtEmpresa) + " inválido.", vbExclamation, "Atenção !!!"
               TxtEmpresa.SetFocus: Exit Sub
            End If
            If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
            If TxtLoja = "" Then TxtLoja.SetFocus: Exit Sub
            If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
        Else
            MsgBox "Empresa não cadastrada no sistema.", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus: Exit Sub
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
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
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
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
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        DoEvents
        TxtCodigo.SetFocus
        Exit Sub
    End If
    If Button.Key = "CmdConsultar" Then
        'CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        'OptEmpresa.Visible = True
        Navega.Visible = True
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Count(*) FROM VinculoEmpresa"
        Set TblVinculoEmpresaAux = AbreTabela.SqlSELECT(SQL)
        'Navega.Max = TblVinculoEmpresaAux(0)
        SQL = " SELECT * FROM VinculoEmpresa ORDER BY Codigo"
        Set TblVinculoEmpresa = AbreTabela.SqlSELECT(SQL)
        TblVinculoEmpresa.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
        DoEvents
        Exit Sub
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "VinculoEmpresa.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de VinculoEmpresa"
        Imprimir.Action = 1
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridVinculoEmpresa.Show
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
        If Codigo <> TxtCodigo Then
            SQL = "SELECT Codigo FROM CadVinculoEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblVinculoEmpresa = AbreTabela.SqlSELECT(SQL)
            If Not (TblVinculoEmpresa.EOF) Then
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
    'OptCodigo_Click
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
    TblVinculoEmpresa.MoveFirst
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
    If TblVinculoEmpresa.BOF Then Exit Sub
    TblVinculoEmpresa.MovePrevious
    If TblVinculoEmpresa.BOF Then Exit Sub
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
    If TblVinculoEmpresa.EOF Then Exit Sub
    TblVinculoEmpresa.MoveNext
    If TblVinculoEmpresa.EOF Then Exit Sub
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
    TblVinculoEmpresa.MoveLast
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
    Navega.SelStart = TblVinculoEmpresa.AbsolutePosition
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
    TblVinculoEmpresa.MoveFirst
    TblVinculoEmpresa.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM VinculoEmpresa"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM VinculoEmpresa"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Codigo"
    Set TblVinculoEmpresa = AbreTabela.SqlSELECT(SQL)
    TblVinculoEmpresa.MoveFirst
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
Private Sub OptEmpresa_Click()
    Screen.MousePointer = vbHourglass
    Limpa_Campos
    On Error Resume Next
    Navega.Min = 0
    SQL = "SELECT Count(*) FROM VinculoEmpresa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM VinculoEmpresa"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " ORDER BY Empresa"
    Set TblVinculoEmpresa = AbreTabela.SqlSELECT(SQL)
    TblVinculoEmpresa.MoveFirst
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
Private Sub TxtCodigo_GotFocus()
    If Opcao = "" Then Exit Sub
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodigo
        FrmGridVinculoEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtCodigo = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        DescricaoCodigo
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    TxtCodigo = MFormat(TxtCodigo, "##")
    DispLblNavegacao
    SQL = "SELECT Codigo FROM VinculoEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblVinculoEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblVinculoEmpresa.EOF) Then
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
Private Sub DescricaoCodigo()
    If TxtCodigo = "" Then Exit Sub
    On Error Resume Next
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCodigoDescricao.Caption = TblCons("Nome")
    Else
        LblCodigoDescricao.Caption = ""
        If TxtEmpresa <> "" Then
            MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção"
            TxtCodigo = ""
            TxtCodigo.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtLoja_GotFocus()
    TxtLoja.SelStart = 0
    TxtLoja.SelLength = Len(TxtLoja)
    TxtLoja.BackColor = &H80000016
End Sub
Private Sub TxtLoja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLoja_KeyPress(KeyAscii As Integer)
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
Private Sub TxtLoja_LostFocus()
    TxtLoja.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtEmpresa_GotFocus()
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
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmpresa_LostFocus()
    TxtEmpresa.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        TxtEmpresa = MFormat(TxtEmpresa, "####")
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    SQL = "SELECT COUNT(*) FROM VinculoEmpresa" + Chr(13)
    SQL = SQL + " WHERE NVL(Loja,0) = 0"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) Then
        FrmVinculoEmpresaLoop.Show
    End If
    ServerOk = ""
End Sub


