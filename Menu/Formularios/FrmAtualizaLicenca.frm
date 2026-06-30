VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{48E59290-9880-11CF-9754-00AA00C00908}#1.0#0"; "MSINET.OCX"
Begin VB.Form FrmAtualizaLicenca 
   Caption         =   "Importação das Licenças de Uso-Arquivo"
   ClientHeight    =   6435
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
   Icon            =   "FrmAtualizaLicenca.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6435
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   8145
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin InetCtlsObjects.Inet Inet1 
         Left            =   540
         Top             =   4290
         _ExtentX        =   1005
         _ExtentY        =   1005
         _Version        =   393216
         URL             =   "http://"
      End
      Begin VB.TextBox txtURl 
         Height          =   315
         Left            =   2220
         TabIndex        =   11
         Text            =   "ftp.superanet.com.br"
         Top             =   6720
         Width           =   2085
      End
      Begin VB.TextBox txtRemotePath 
         Height          =   315
         Left            =   420
         TabIndex        =   10
         Text            =   "txtRemotePath"
         Top             =   6600
         Width           =   1395
      End
      Begin VB.CommandButton cmdChangeDirectory 
         Caption         =   "cmdChangeDirectory"
         Height          =   465
         Left            =   450
         TabIndex        =   9
         Top             =   7110
         Width           =   915
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Command1"
         Height          =   495
         Left            =   360
         TabIndex        =   8
         Top             =   1470
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.OptionButton OptOpcao 
         Caption         =   "FTP"
         Height          =   315
         Index           =   1
         Left            =   6300
         TabIndex        =   7
         Top             =   3720
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.OptionButton OptOpcao 
         Caption         =   "Arquivo"
         Height          =   315
         Index           =   0
         Left            =   3660
         TabIndex        =   6
         Top             =   3720
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.Frame FraArquivo 
         Height          =   1185
         Left            =   1830
         TabIndex        =   3
         Top             =   4020
         Width           =   7905
         Begin VB.TextBox TxtArquivo 
            Height          =   315
            Left            =   1380
            Locked          =   -1  'True
            MaxLength       =   100
            TabIndex        =   4
            Top             =   500
            Width           =   5310
         End
         Begin VB.Label LblArquivo 
            AutoSize        =   -1  'True
            Caption         =   "&Arquivo :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   510
            TabIndex        =   5
            Top             =   500
            Width           =   735
         End
         Begin VB.Image CmdLocalizar 
            Height          =   555
            Left            =   7020
            Picture         =   "FrmAtualizaLicenca.frx":058A
            Stretch         =   -1  'True
            ToolTipText     =   "Localizar Arquivos"
            Top             =   390
            Width           =   555
         End
      End
      Begin VB.CommandButton CmdOK 
         Height          =   900
         Left            =   120
         Picture         =   "FrmAtualizaLicenca.frx":0E54
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5400
         Width           =   5500
      End
      Begin VB.CommandButton CmdCancel 
         Height          =   900
         Left            =   5820
         Picture         =   "FrmAtualizaLicenca.frx":115E
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5400
         Width           =   5500
      End
      Begin MSComDlg.CommonDialog CdlAbrir 
         Left            =   5460
         Top             =   5940
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         DefaultExt      =   "Txt"
         FontName        =   "Arial"
         FromPage        =   1
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "IMPORTAÇÃO BASE ARQUIVO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2595
         Left            =   2550
         TabIndex        =   12
         Top             =   600
         Width           =   6585
      End
      Begin VB.Image Image3 
         BorderStyle     =   1  'Fixed Single
         Height          =   3165
         Left            =   1830
         Picture         =   "FrmAtualizaLicenca.frx":1468
         Stretch         =   -1  'True
         Top             =   330
         Visible         =   0   'False
         Width           =   7905
      End
   End
End
Attribute VB_Name = "FrmAtualizaLicenca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Open "C:\LINNER\WEB.INI" For Output As #1
'        Print #1, ";SOBE COTAÇÃO WEB PARA O SERVIDOR FTP."
'        'Print #1, "OPEN 201.16.217.193"
'        Print #1, "OPEN ftp.superanet.com.br"
'        Print #1, "USER"
'       'Print #1, "superanet_upd"
'        Print #1, "superanet"
'        Print #1, "topcat10"
'        Print #1, "DIR"
'        Print #1, "CD WEB"
'        Print #1, "CD LIBERACAO"
'        'Print #1, "CD CLIENTES"
'        'Print #1, "CD " + PastaWeb
'        Print #1, "GET " + Arqs + " C:\LINNER\" + Arqs
'        Print #1, "CLOSE"
'        Print #1, "BYE"
'        Close #1
Private Sub Command1_Click()
        '***********************************************
        SQL = "SELECT CodSuperus FROM CadEmpresa WHERE Codigo = '01'"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Num = CStr(TblCons("CodSuperus"))
        Arqs = CStr(TblCons("CodSuperus")) + ".TXT"
        Set TblCons = Nothing
        '***********************************************
        Arq = Arqs
        Arqs = "\WEB\LIBERACAO\" + Arqs
        Cam = "\WEB\LIBERACAO"
        '***********************************************
        Inet1.URL = "ftp://superanet:topcat10@ftp.superanet.com.br"
        Inet1.UserName = "superanet"
        Inet1.Password = "topcat10"
        Inet1.Execute "ftp://superanet:topcat10@ftp.superanet.com.br", "GET " + MChrStr(Arqs) + " " + MChrStr("C:\LINNER\" + Arq)
        '***********************************************
        Screen.MousePointer = vbHourglass
        '***********************************************
        While Not (ArquivExiste("C:\LINNER\" + Arq))
            Inet1.Execute "ftp://superanet:topcat10@ftp.superanet.com.br", "RECV  " + Arqs + " C:\LINNER\t" + Arq
            DoEvents
        Wend
        Inet1.Execute , "CLOSE"
        '***********************************************
        Screen.MousePointer = 0
        '***********************************************
End Sub

Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
End Sub
Private Sub CmdLocalizar_Click()
    TipArq = "Txt"
    '****************************************************************************************************************************
    CdlAbrir.InitDir = GetSetting(appname:=App.Title, Section:="Arqss", Key:=TipArq, Default:="F:\Extrato")
    CdlAbrir.Filter = "Arquivos Texto (*." + TipArq + ") | " + "*." + TipArq + ""
    CdlAbrir.FileName = ""
    CdlAbrir.ShowOpen
    '****************************************************************************************************************************
    NomArq = CdlAbrir.FileName
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then Exit For
        Next
        SaveSetting appname:=App.Title, Section:="Arqss", Key:=TipArq, setting:=Left(NomArq, A)
        '************************************************************************************************************************
        If Len(NomArq) = 0 Then CmdCancel.SetFocus: Exit Sub
        Programa = Mid(NomArq, A)
        Barra = 0
        For A = Len(NomArq) To 1 Step -1
            If Mid(NomArq, A, 1) = "\" Then
                Barra = Barra + 1
                If Barra = 2 Then
                    ArqDes = Right(NomArq, Len(NomArq) - A)
                    ArqDes = Mid(Left(ArqDes, Len(ArqDes) - 4), 5)
                    Exit For
                End If
            End If
        Next A
        TxtArquivo = UCase(NomArq)
End Sub
Private Sub CmdOk_Click()
    On Error Resume Next
    '***********************************************
    CmdOk.Enabled = False
    CmdCancel.Enabled = False
    '***********************************************
    If OptOpcao(1).Value = True Then
        '***********************************************
        SQL = "SELECT CodSuperus FROM CadEmpresa WHERE Codigo = '01'"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Num = CStr(TblCons("CodSuperus"))
        Arqs = CStr(TblCons("CodSuperus")) + ".TXT"
        Set TblCons = Nothing
        '***********************************************
        Open "C:\LINNER\WEB.INI" For Output As #1
        Print #1, ";SOBE COTAÇÃO WEB PARA O SERVIDOR FTP."
        'Print #1, "OPEN 201.16.217.193"
        Print #1, "OPEN ftp.superanet.com.br"
        Print #1, "USER"
       'Print #1, "superanet_upd"
        Print #1, "superanet"
        Print #1, "topcat10"
        Print #1, "DIR"
        Print #1, "CD WEB"
        Print #1, "CD LIBERACAO"
        'Print #1, "CD CLIENTES"
        'Print #1, "CD " + PastaWeb
        Print #1, "GET " + Arqs + " C:\LINNER\" + Arqs
        Print #1, "CLOSE"
        Print #1, "BYE"
        Close #1
        '***********************************************
        Screen.MousePointer = vbHourglass
        '***********************************************
        Arq = "FTP -n -s:" + Chr(34) + "C:\LINNER\WEB.INI" + Chr(34)
        Call MShell(Arq, False)
        '***********************************************
        ArqIn = "C:\LINNER\" + Arqs
    End If
    If OptOpcao(0).Value = True Then
       ArqIn = TxtArquivo
    End If
    '***********************************************
    WhileArquivExiste (ArqIn)
    '***********************************************
    SQL = "DELETE SenhaLiberacao"
    AbreTabela.SqlSELECT (SQL)
    '***********************************************
    Open ArqIn For Input As #1
    While Not (EOF(1))
        Line Input #1, Wz
        If Len(Trim(Wz)) <> 0 Then
            Cnpj = Mid(Wz, 1, 18)
            Produto = Mid(Wz, 39, 2)
            Senha = Trim(Mid(Wz, 41))
            Documento = Num
            PeriodoIni = Mid(Wz, 19, 10)
            PeriodoFim = Mid(Wz, 29, 10)
            SQL = " INSERT INTO SenhaLiberacao (" + Chr(13)
            SQL = SQL + " Cnpj," + Chr(13)
            SQL = SQL + " Produto," + Chr(13)
            SQL = SQL + " Senha," + Chr(13)
            SQL = SQL + " Documento," + Chr(13)
            SQL = SQL + " PeriodoIni," + Chr(13)
            SQL = SQL + " PeriodoFim)" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(Cnpj) + "," + Chr(13)
            SQL = SQL + MSqlStr(Produto) + "," + Chr(13)
            SQL = SQL + MSqlStr(Senha) + "," + Chr(13)
            SQL = SQL + MSqlStr(Documento) + "," + Chr(13)
            SQL = SQL + MSqlDat(PeriodoIni) + "," + Chr(13)
            SQL = SQL + MSqlDat(PeriodoFim) + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
    Wend
    '***********************************************
    Screen.MousePointer = 0
    '***********************************************
    Close
    If ArquivExiste("C:\LINNER\WEB.INI") Then
        Kill "C:\LINNER\WEB.INI"
    End If
    Me.Hide
    If VerificaLiberacao = False Then
        MsgBox " Falha ao Atualizar Licença, Senhas de Liberação não foram atualizadas, Informe a Linner ou ao departamento de Informática a seguinte mensagem ... ", vbCritical, "Atenção!!!"
    Else
        MsgBox "Atualizado com Sucesso ...", vbInformation, "Atenção ! ! !"
    End If
    Me.Show: DoEvents
    Unload Me
End Sub

Private Sub OptOpcao_Click(Index As Integer)
    If Index = 0 Then
       FraArquivo.Visible = True
    Else
       FraArquivo.Visible = False
    End If
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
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
Private Sub CmdCancel_Click()
    Unload Me
End Sub





'''Voce deve adicionar o componente Microsoft internet transfer control 5.0 que
'''ja ver com o VB.
'''
'''Exemplos:
'''
''''Faz a conexão com o servidor......
'''Private Sub Form_Load()
'''Inet1.URL = "FTP://ftp.myCompany.com"
'''Inet1.Password = "I(3Lei#4"
'''Inet1.UserName = "Guest"
'''Text1.Text = Inet1.OpenURL
'''End Sub
'''
''''Recebe arquivos......
'''Private Sub cmdGET_Click()
'''Inet1.Execute txtURL.Text, _
'''"GET GetThis.txt C:\MyDocuments\GotThis.txt"
'''End Sub
'''
''''Envia arquivos........
'''Private Sub cmdSEND_Click()
'''Inet1.Execute txtURL.Text, _
'''"SEND C:\MyDocuments\Send.txt SentDocs\Sent.txt"
'''End Sub
'''
''''Altera Diretorio........
'''Private Sub cmdChangeDirectory_Click()
'''Inet1.Execute txtURL.Text, "CD " & txtRemotePath.Text
'''End Sub
'''
''''Deleta Arquivos........
'''Private Sub cmdDELETE_Click()
'''Inet1.Execute txtURL.Text, "DELETE " & txtRemotePath.Text
'''End Sub
'''
''''Lista Arquivos do Diretório........
'''Private Sub cmdDIR_Click()
'''Inet1.Execute txtURL.Text, "DIR FindThis.txt"
'''End Sub
'''
'''Enfim ... isso eh o básico ! Chama a ajuda do controle para ter uma visão mais ampla !




























Private Sub cmdChangeDirectory_Click()
   ' Change directory to txtRemotePath.
   
   
     '***********************************************
        SQL = "SELECT CodSuperus FROM CadEmpresa WHERE Codigo = '01'"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Num = CStr(TblCons("CodSuperus"))
        Arqs = CStr(TblCons("CodSuperus")) + ".TXT"
        Set TblCons = Nothing
        '***********************************************
        Arq = Arqs
        Arqs = "\WEB\LIBERACAO\" + Arqs
        '***********************************************
        txtRemotePath = Arqs
   
   
   
   
   
   
   
   
   
   Inet1.Execute txtURl.Text, "CD " & _
   txtRemotePath.Text
End Sub
''''
''''Private Sub cmdDELETE_Click()
''''   ' Delete the directory in txtRemotePath.
''''   Inet1.Execute txtURL.Text, "DELETE " & _
''''   txtRemotePath.Text
''''End Sub
''''
''''Private Sub cmdDIR_Click()
''''   Inet1.Execute txtURL.Text, "DIR FindThis.txt"
''''End Sub
''''
''''Private Sub cmdGET_Click()
''''   Inet1.Execute txtURL.Text, _
''''   "GET GetThis.txt C:\MyDocuments\GotThis.txt"
''''End Sub
''''
''''Private Sub cmdSEND_Click()
''''   Inet1.Execute txtURL.Text, _
''''   "SEND C:\MyDocuments\Send.txt SentDocs\Sent.txt"
''''End Sub
''''
''''Private Sub Inet1_StateChanged(ByVal State As Integer)
''''   ' Retrieve server response using the GetChunk
''''   ' method when State = 12.
''''
''''   Dim vtData As Variant ' Data variable.
''''   Select Case State
''''   ' ... Other cases not shown.
''''   Case icError ' 11
''''      ' In case of error, return ResponseCode and
''''      ' ResponseInfo.
''''      vtData = Inet1.ResponseCode & ":" & _
''''      Inet1.ResponseInfo
''''   Case icResponseCompleted ' 12
''''      Dim vtData As Variant
''''      Dim strData As String
''''      Dim bDone As Boolean: bDone = False
''''
''''      ' Get first chunk.
''''      vtData = Inet1.GetChunk(1024, icString)
''''      DoEvents
''''
''''      Do While Not bDone
''''         strData = strData & vtData
''''         ' Get next chunk.
''''         vtData = Inet1.GetChunk(1024, icString)
''''         DoEvents
''''
''''         If Len(vtData) = 0 Then
''''            bDone = True
''''         End If
''''      Loop
''''      TxtData.Text = strData
''''   End Select
''''
''''End Sub









