VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmContContabilista 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro do Contabilista"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11505
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmContContabilista.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11192
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.Frame Frame1 
         Height          =   3675
         Left            =   360
         TabIndex        =   1
         Top             =   690
         Width           =   10785
         Begin VB.TextBox TxtEmail 
            Height          =   315
            Left            =   1350
            MaxLength       =   60
            TabIndex        =   32
            Top             =   3100
            Width           =   6880
         End
         Begin VB.TextBox TxtFax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9000
            MaxLength       =   12
            TabIndex        =   12
            Top             =   1350
            Width           =   1450
         End
         Begin VB.TextBox TxtFone 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9000
            MaxLength       =   12
            TabIndex        =   10
            Top             =   1000
            Width           =   1450
         End
         Begin VB.TextBox TxtBairro 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   28
            Top             =   2400
            Width           =   6000
         End
         Begin VB.TextBox TxtComplemento 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   30
            Top             =   2750
            Width           =   6000
         End
         Begin VB.TextBox TxtNumero 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7360
            MaxLength       =   5
            TabIndex        =   26
            Top             =   2050
            Width           =   880
         End
         Begin VB.TextBox TxtEndereco 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   25
            Top             =   2050
            Width           =   6000
         End
         Begin VB.TextBox TxtCep 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   8
            TabIndex        =   22
            Top             =   1700
            Width           =   960
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6150
            MaxLength       =   10
            TabIndex        =   20
            Top             =   1350
            Width           =   1200
         End
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   10
            TabIndex        =   18
            Top             =   1350
            Width           =   1200
         End
         Begin VB.TextBox TxtCrc 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9000
            MaxLength       =   11
            TabIndex        =   8
            Top             =   650
            Width           =   1450
         End
         Begin VB.TextBox TxtIeRg 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   6000
            MaxLength       =   11
            TabIndex        =   16
            Top             =   1000
            Width           =   1350
         End
         Begin VB.TextBox TxtCnpjCpf 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   11
            TabIndex        =   14
            Top             =   1000
            Width           =   1680
         End
         Begin VB.TextBox TxtContabilista 
            Height          =   315
            Left            =   1350
            MaxLength       =   50
            TabIndex        =   6
            Top             =   650
            Width           =   6000
         End
         Begin VB.TextBox TxtEmpresa 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            Locked          =   -1  'True
            MaxLength       =   2
            TabIndex        =   3
            Top             =   300
            Width           =   420
         End
         Begin VB.Label LblEmail 
            AutoSize        =   -1  'True
            Caption         =   "&Email :"
            Height          =   210
            Left            =   150
            TabIndex        =   31
            Top             =   3100
            Width           =   450
         End
         Begin VB.Label LblFax 
            AutoSize        =   -1  'True
            Caption         =   "&Fax :"
            Height          =   210
            Left            =   8400
            TabIndex        =   11
            Top             =   1350
            Width           =   360
         End
         Begin VB.Label LblFone 
            AutoSize        =   -1  'True
            Caption         =   "&Fone :"
            Height          =   210
            Left            =   8400
            TabIndex        =   9
            Top             =   1005
            Width           =   450
         End
         Begin VB.Label LblBairro 
            AutoSize        =   -1  'True
            Caption         =   "&Bairro :"
            Height          =   210
            Left            =   150
            TabIndex        =   27
            Top             =   2400
            Width           =   525
         End
         Begin VB.Label LblComplemento 
            AutoSize        =   -1  'True
            Caption         =   "&Complemento :"
            Height          =   210
            Left            =   150
            TabIndex        =   29
            Top             =   2750
            Width           =   1050
         End
         Begin VB.Label LblEmpresaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1800
            TabIndex        =   4
            Top             =   300
            Width           =   5550
         End
         Begin VB.Label LblEndereco 
            AutoSize        =   -1  'True
            Caption         =   "&Endereço :"
            Height          =   210
            Left            =   150
            TabIndex        =   24
            Top             =   2050
            Width           =   780
         End
         Begin VB.Label LblCepDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2350
            TabIndex        =   23
            Top             =   1700
            Width           =   5895
         End
         Begin VB.Label LblCep 
            AutoSize        =   -1  'True
            Caption         =   "&Cep :"
            Height          =   210
            Left            =   150
            TabIndex        =   21
            Top             =   1700
            Width           =   375
         End
         Begin VB.Label LblDataTermino 
            AutoSize        =   -1  'True
            Caption         =   "&Data Termino :"
            Height          =   210
            Left            =   4900
            TabIndex        =   19
            Top             =   1350
            Width           =   1035
         End
         Begin VB.Label LblDataInicio 
            AutoSize        =   -1  'True
            Caption         =   "&Data Inicio :"
            Height          =   210
            Left            =   150
            TabIndex        =   17
            Top             =   1350
            Width           =   825
         End
         Begin VB.Label LblCrc 
            AutoSize        =   -1  'True
            Caption         =   "&Crc :"
            Height          =   210
            Left            =   8400
            TabIndex        =   7
            Top             =   645
            Width           =   345
         End
         Begin VB.Label LblIeRg 
            AutoSize        =   -1  'True
            Caption         =   "&Inscr.Est./Rg :"
            Height          =   210
            Left            =   4900
            TabIndex        =   15
            Top             =   1005
            Width           =   1005
         End
         Begin VB.Label LblCnpjCpf 
            AutoSize        =   -1  'True
            Caption         =   "&Cpf :"
            Height          =   210
            Left            =   150
            TabIndex        =   13
            Top             =   1005
            Width           =   345
         End
         Begin VB.Label LblContabilista 
            AutoSize        =   -1  'True
            Caption         =   "&Contabilista :"
            Height          =   210
            Left            =   150
            TabIndex        =   5
            Top             =   650
            Width           =   915
         End
         Begin VB.Label LblEmpresa 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa :"
            Height          =   210
            Left            =   150
            TabIndex        =   2
            Top             =   300
            Width           =   720
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   800
         Left            =   6210
         Picture         =   "FrmContContabilista.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   5130
         Width           =   5000
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "&OK"
         Height          =   800
         Left            =   420
         Picture         =   "FrmContContabilista.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   5100
         Width           =   5000
      End
   End
End
Attribute VB_Name = "FrmContContabilista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Esquema As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    Ativa_Campos
    Ler_Tabela
    TxtContabilista.SetFocus
End Sub
Private Sub Ativa_Campos()
    TxtEmpresa.Enabled = True
    TxtContabilista.Enabled = True
    TxtCnpjCpf.Enabled = True
    TxtIeRg.Enabled = True
    TxtCrc.Enabled = True
    TxtDataInicio.Enabled = True
    TxtDataTermino.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtComplemento.Enabled = True
    TxtBairro.Enabled = True
    TxtFone.Enabled = True
    TxtFax.Enabled = True
    TxtEmail.Enabled = True
End Sub
Private Sub Ler_Tabela()
    Limpa_Campos
    TxtEmpresa = TblWorkEmp("Empresa")
    SQL = "SELECT * FROM ContFpgManad WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblContFpgManad = AbreTabela.SqlSELECT(SQL)
    If Not (TblContFpgManad.EOF) Then
        If Not (IsNull(TblContFpgManad("Contabilista"))) Then TxtContabilista = Trim(TblContFpgManad("Contabilista")) Else TxtContabilista = ""
        If Not (IsNull(TblContFpgManad("CnpjCpf"))) Then TxtCnpjCpf = Trim(TblContFpgManad("CnpjCpf")) Else TxtCnpjCpf = ""
        If Not (IsNull(TblContFpgManad("IeRg"))) Then TxtIeRg = Trim(TblContFpgManad("IeRg")) Else TxtIeRg = ""
        If Not (IsNull(TblContFpgManad("Crc"))) Then TxtCrc = Trim(TblContFpgManad("Crc")) Else TxtCrc = ""
        If Not (IsNull(TblContFpgManad("DataInicio"))) Then TxtDataInicio = Trim(TblContFpgManad("DataInicio")) Else TxtDataInicio = ""
        If Not (IsNull(TblContFpgManad("DataTermino"))) Then TxtDataTermino = Trim(TblContFpgManad("DataTermino")) Else TxtDataTermino = ""
        If Not (IsNull(TblContFpgManad("Cep"))) Then TxtCep = Trim(TblContFpgManad("Cep")) Else TxtCep = ""
        If Not (IsNull(TblContFpgManad("Endereco"))) Then TxtEndereco = Trim(TblContFpgManad("Endereco")) Else TxtEndereco = ""
        If Not (IsNull(TblContFpgManad("Numero"))) Then TxtNumero = Trim(TblContFpgManad("Numero")) Else TxtNumero = ""
        If Not (IsNull(TblContFpgManad("Complemento"))) Then TxtComplemento = Trim(TblContFpgManad("Complemento")) Else TxtComplemento = ""
        If Not (IsNull(TblContFpgManad("Bairro"))) Then TxtBairro = Trim(TblContFpgManad("Bairro")) Else TxtBairro = ""
        If Not (IsNull(TblContFpgManad("Fone"))) Then TxtFone = Trim(TblContFpgManad("Fone")) Else TxtFone = ""
        If Not (IsNull(TblContFpgManad("Fax"))) Then TxtFax = Trim(TblContFpgManad("Fax")) Else TxtFax = ""
        If Not (IsNull(TblContFpgManad("Email"))) Then TxtEmail = Trim(TblContFpgManad("Email")) Else TxtEmail = ""
    End If
    DescricaoEmpresa
    DescricaoCep
End Sub
Private Sub Limpa_Campos()
    FocoPoint = False
    TxtContabilista = ""
    TxtCnpjCpf = ""
    TxtIeRg = ""
    TxtCrc = ""
    TxtDataInicio = ""
    TxtDataTermino = ""
    TxtCep = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtComplemento = ""
    TxtBairro = ""
    TxtUf = ""
    TxtFone = ""
    TxtFax = ""
    TxtEmail = ""
    LblCepDescricao.Caption = ""
    FocoPoint = False
    TxtEmpresa.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    '****************************************************************************************************************************
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtContabilista = "" Then TxtContabilista.SetFocus: Exit Sub
    If TxtCnpjCpf = "" Then TxtCnpjCpf.SetFocus: Exit Sub
    If TxtIeRg = "" Then TxtIeRg.SetFocus: Exit Sub
    If TxtCrc = "" Then TxtCrc.SetFocus: Exit Sub
    If TxtDataInicio = "" Then TxtDataInicio.SetFocus: Exit Sub
    If TxtDataTermino = "" Then TxtDataTermino.SetFocus: Exit Sub
    If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    If TxtComplemento = "" Then TxtComplemento.SetFocus: Exit Sub
    If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
    If TxtFone = "" Then TxtFone.SetFocus: Exit Sub
    If TxtFax = "" Then TxtFax.SetFocus: Exit Sub
    If TxtEmail = "" Then TxtEmail.SetFocus: Exit Sub
    If TxtContabilista = "" Then TxtContabilista.SetFocus: Exit Sub
    If TxtCnpjCpf = "" Then TxtCnpjCpf.SetFocus: Exit Sub
    If TxtIeRg = "" Then TxtIeRg.SetFocus: Exit Sub
    If TxtCrc = "" Then TxtCrc.SetFocus: Exit Sub
    If TxtDataInicio = "" Then TxtDataInicio.SetFocus: Exit Sub
    If TxtDataTermino = "" Then TxtDataTermino.SetFocus: Exit Sub
    If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    If TxtComplemento = "" Then TxtComplemento.SetFocus: Exit Sub
    If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
    If TxtFone = "" Then TxtFone.SetFocus: Exit Sub
    If TxtFax = "" Then TxtFax.SetFocus: Exit Sub
    If TxtEmail = "" Then TxtEmail.SetFocus: Exit Sub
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
    NCpo = NCpo + 1: Cpo(NCpo) = "Contabilista": CpoTxt(NCpo) = TxtContabilista: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "CnpjCpf": CpoTxt(NCpo) = TxtCnpjCpf: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "IeRg": CpoTxt(NCpo) = TxtIeRg: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "Crc": CpoTxt(NCpo) = TxtCrc: CpoMas(NCpo) = "A11"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataInicio": CpoTxt(NCpo) = TxtDataInicio: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataTermino": CpoTxt(NCpo) = TxtDataTermino: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cep": CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: Cpo(NCpo) = "Endereco": CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A5"
    NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = TxtComplemento: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Bairro": CpoTxt(NCpo) = TxtBairro: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fone": CpoTxt(NCpo) = TxtFone: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: Cpo(NCpo) = "Fax": CpoTxt(NCpo) = TxtFax: CpoMas(NCpo) = "A12"
    NCpo = NCpo + 1: Cpo(NCpo) = "Email": CpoTxt(NCpo) = TxtEmail: CpoMas(NCpo) = "A60"
    Screen.MousePointer = vbHourglass
    SQL = "DELETE ContFpgManad WHERE Empresa = " + MSqlStr(TxtEmpresa)
    AbreTabela.SqlSELECT (SQL)
    SQL = "INSERT INTO ContFpgManad(" + Chr(13)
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
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub DescricaoEmpresa()
    If TxtEmpresa = "" Then Exit Sub
    SQL = "SELECT Nome FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblEmpresaDescricao.Caption = Trim(TblCons("Nome"))
    Set TblCons = Nothing
End Sub
Private Sub TxtContabilista_GotFocus()
    TxtContabilista.SelStart = 0
    TxtContabilista.SelLength = Len(TxtContabilista)
    TxtContabilista.BackColor = &H80000016
End Sub
Private Sub TxtContabilista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabilista_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContabilista_LostFocus()
    TxtContabilista.BackColor = &H80000005
End Sub
Private Sub TxtCnpjCpf_GotFocus()
    TxtCnpjCpf.SelStart = 0
    TxtCnpjCpf.SelLength = Len(TxtCnpjCpf)
    TxtCnpjCpf.BackColor = &H80000016
End Sub
Private Sub TxtCnpjCpf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCnpjCpf_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCnpjCpf_LostFocus()
    TxtCnpjCpf.BackColor = &H80000005
    If Len(TxtCnpjCpf) <> 0 Then
        TxtCnpjCpf = PFormat(TxtCnpjCpf, "{###########}")
    End If
End Sub
Private Sub TxtIeRg_GotFocus()
    TxtIeRg.SelStart = 0
    TxtIeRg.SelLength = Len(TxtIeRg)
    TxtIeRg.BackColor = &H80000016
End Sub
Private Sub TxtIeRg_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtIeRg_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIeRg_LostFocus()
    TxtIeRg.BackColor = &H80000005
End Sub
Private Sub TxtCrc_GotFocus()
    TxtCrc.SelStart = 0
    TxtCrc.SelLength = Len(TxtCrc)
    TxtCrc.BackColor = &H80000016
End Sub
Private Sub TxtCrc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCrc_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCrc_LostFocus()
    TxtCrc.BackColor = &H80000005
End Sub
Private Sub TxtDataInicio_GotFocus()
    If TxtEmpresa <> "" And (TxtDataInicio = "" Or Val(TxtDataInicio) = 0) Then
        TxtDataInicio = CStr(TblWorkEmp("Data"))
    End If
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataInicio)
    TxtDataInicio.BackColor = &H80000016
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDataInicio_LostFocus()
    TxtDataInicio.BackColor = &H80000005
    If Len(TxtDataInicio) <> 0 Then
        Set Foco = Me.TxtDataInicio
        TxtDataInicio = MFormat(TxtDataInicio, "##/##/####")
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    If TxtEmpresa <> "" And (TxtDataTermino = "" Or Val(TxtDataTermino) = 0) Then
        TxtDataTermino = CStr(TblWorkEmp("Data"))
    End If
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
    TxtDataTermino.BackColor = &H80000016
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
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
Private Sub TxtDataTermino_LostFocus()
    TxtDataTermino.BackColor = &H80000005
    If Len(TxtDataTermino) <> 0 Then
        Set Foco = Me.TxtDataTermino
        TxtDataTermino = MFormat(TxtDataTermino, "##/##/####")
    End If
End Sub
Private Sub TxtCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCep.SelStart = 0
    TxtCep.SelLength = Len(TxtCep)
    TxtCep.BackColor = &H80000016
End Sub
Private Sub TxtCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCep_LostFocus()
    TxtCep.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        TxtCep = PFormat(TxtCep, "########")
        DescricaoCep
    End If
End Sub
Private Sub DescricaoCep()
    If TxtCep = "" Then Exit Sub
    On Error Resume Next
    CepPadrao = TxtCep: VerCepPadrao
    SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TxtCep)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And TxtBairro = "" Then TxtBairro = TblCons("Bairro")
    Else
        LblCepDescricao.Caption = ""
        If TxtCep <> "" Then
            MsgBox "Cep Não Cadastrado", vbExclamation, "Atenção"
            TxtCep = ""
            TxtCep.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
End Sub
Private Sub TxtNumero_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtNumero = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtNumero
        FrmGridNumero.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtComplemento_GotFocus()
    TxtComplemento.SelStart = 0
    TxtComplemento.SelLength = Len(TxtComplemento)
    TxtComplemento.BackColor = &H80000016
End Sub
Private Sub TxtComplemento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtComplemento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
    TxtBairro.BackColor = &H80000016
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtFone_GotFocus()
    TxtFone.SelStart = 0
    TxtFone.SelLength = Len(TxtFone)
    TxtFone.BackColor = &H80000016
End Sub
Private Sub TxtFone_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFone_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFone_LostFocus()
    TxtFone.BackColor = &H80000005
End Sub
Private Sub TxtFax_GotFocus()
    TxtFax.SelStart = 0
    TxtFax.SelLength = Len(TxtFax)
    TxtFax.BackColor = &H80000016
End Sub
Private Sub TxtFax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFax_LostFocus()
    TxtFax.BackColor = &H80000005
End Sub
Private Sub TxtEmail_GotFocus()
    TxtEmail.SelStart = 0
    TxtEmail.SelLength = Len(TxtEmail)
    TxtEmail.BackColor = &H80000016
End Sub
Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmail_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEmail.BackColor = &H80000005
End Sub
Private Sub CmdOK_Click()
    Botao_Gravar
End Sub
Private Sub TxtArqTexto_GotFocus()
    TxtArqTexto.SelStart = 0
    TxtArqTexto.SelLength = Len(TxtArqTexto)
    TxtArqTexto.BackColor = &H80000016
End Sub
Private Sub TxtArqTexto_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     Sendkeys "{TAB}"
     Exit Sub
    End If
End Sub
Private Sub TxtArqTexto_LostFocus()
    TxtArqTexto.BackColor = &H80000005
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

