VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmESocialS1250 
   Caption         =   "S-1250-Aquisição de Produção Rural"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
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
   Icon            =   "FrmESocialS1250.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FramePrincipal 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11445
      Begin VB.Frame FraLista 
         Height          =   3450
         Left            =   11130
         TabIndex        =   40
         Top             =   1560
         Visible         =   0   'False
         Width           =   11355
         Begin VB.ListBox ListaLista 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2865
            Left            =   100
            TabIndex        =   41
            ToolTipText     =   "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
            Top             =   450
            Width           =   11085
         End
         Begin VB.Label LblTitLista 
            BackColor       =   &H80000002&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000E&
            Height          =   210
            Left            =   130
            TabIndex        =   42
            Top             =   230
            Width           =   11000
         End
      End
      Begin VB.Frame FraRecibo 
         Height          =   3450
         Left            =   10890
         TabIndex        =   37
         Top             =   2850
         Visible         =   0   'False
         Width           =   11355
         Begin VB.ListBox ListaRecibo 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2865
            Left            =   100
            TabIndex        =   39
            ToolTipText     =   "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
            Top             =   450
            Width           =   11085
         End
         Begin VB.Label LblTitRecibo 
            BackColor       =   &H80000002&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000E&
            Height          =   210
            Left            =   130
            TabIndex        =   38
            Top             =   230
            Width           =   11000
         End
      End
      Begin VB.TextBox TxtUrl_Retorno 
         Height          =   315
         Left            =   2200
         TabIndex        =   20
         Top             =   3850
         Visible         =   0   'False
         Width           =   8400
      End
      Begin VB.TextBox TxtUrl_S1250 
         Height          =   315
         Left            =   2205
         TabIndex        =   22
         Top             =   4200
         Visible         =   0   'False
         Width           =   8400
      End
      Begin VB.TextBox TxtTipoMovimento 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6630
         MaxLength       =   3
         TabIndex        =   7
         Top             =   1200
         Width           =   500
      End
      Begin VB.TextBox TxtRat 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9510
         TabIndex        =   10
         Top             =   1600
         Width           =   1080
      End
      Begin VB.TextBox TxtSenar 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9510
         TabIndex        =   13
         Top             =   2000
         Width           =   1080
      End
      Begin VB.Frame FraR1000 
         BorderStyle     =   0  'None
         Height          =   250
         Left            =   7100
         TabIndex        =   31
         Top             =   200
         Visible         =   0   'False
         Width           =   3300
         Begin VB.OptionButton OptS1250 
            Caption         =   "Exclusão"
            Height          =   210
            Index           =   2
            Left            =   2200
            TabIndex        =   34
            Top             =   80
            Width           =   1000
         End
         Begin VB.OptionButton OptS1250 
            Caption         =   "Alteração"
            Height          =   210
            Index           =   1
            Left            =   1100
            TabIndex        =   33
            Top             =   80
            Width           =   1000
         End
         Begin VB.OptionButton OptS1250 
            Caption         =   "Inclusão"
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
            Index           =   0
            Left            =   0
            TabIndex        =   32
            Top             =   80
            Value           =   -1  'True
            Width           =   1000
         End
      End
      Begin VB.TextBox TxtRecibo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   850
         TabIndex        =   35
         Top             =   1710
         Visible         =   0   'False
         Width           =   2760
      End
      Begin VB.TextBox TxtUrl_Lote 
         Height          =   315
         Left            =   2200
         TabIndex        =   18
         Top             =   3500
         Visible         =   0   'False
         Width           =   8400
      End
      Begin VB.Frame FraRetificado 
         BorderStyle     =   0  'None
         Height          =   240
         Left            =   120
         TabIndex        =   29
         Top             =   180
         Width           =   3600
         Begin VB.OptionButton OptRetificado 
            Caption         =   "Retorno"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800080&
            Height          =   225
            Index           =   2
            Left            =   2600
            TabIndex        =   28
            Top             =   0
            Width           =   1100
         End
         Begin VB.OptionButton OptRetificado 
            Caption         =   "Retificado"
            ForeColor       =   &H000000FF&
            Height          =   225
            Index           =   1
            Left            =   1200
            TabIndex        =   27
            Top             =   0
            Width           =   1100
         End
         Begin VB.OptionButton OptRetificado 
            Caption         =   "Normal"
            Height          =   225
            Index           =   0
            Left            =   0
            TabIndex        =   30
            Top             =   0
            Value           =   -1  'True
            Width           =   945
         End
      End
      Begin VB.Frame FraPeriodo 
         BorderStyle     =   0  'None
         Height          =   420
         Left            =   90
         TabIndex        =   26
         Top             =   2100
         Width           =   3495
         Begin VB.TextBox TxtDataInicio 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   750
            MaxLength       =   10
            TabIndex        =   2
            Top             =   50
            Width           =   1200
         End
         Begin VB.TextBox TxtDataTermino 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2300
            MaxLength       =   10
            TabIndex        =   4
            Top             =   50
            Width           =   1200
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "&Periodo :"
            Height          =   210
            Left            =   0
            TabIndex        =   1
            Top             =   45
            Width           =   630
         End
         Begin VB.Label LblDataA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2050
            TabIndex        =   3
            Top             =   50
            Width           =   120
         End
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   3210
         TabIndex        =   16
         Top             =   3100
         Visible         =   0   'False
         Width           =   6840
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   7400
         Picture         =   "FrmESocialS1250.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Sair"
         Top             =   4700
         Width           =   3333
      End
      Begin VB.CommandButton CmdListar 
         Caption         =   "&Listar"
         Height          =   1000
         Left            =   4050
         Picture         =   "FrmESocialS1250.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Bloco de Notas"
         Top             =   4700
         Width           =   3333
      End
      Begin VB.CommandButton CmdGerarValidar 
         Caption         =   "&Gerar/Validar XSD"
         Height          =   1000
         Left            =   670
         Picture         =   "FrmESocialS1250.frx":1262
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Gerar arquivo XML"
         Top             =   4700
         Width           =   3333
      End
      Begin MSComDlg.CommonDialog CdlAbrir 
         Left            =   30
         Top             =   5850
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         CancelError     =   -1  'True
      End
      Begin Threed.SSFrame FraAmbiente 
         Height          =   645
         Left            =   5130
         TabIndex        =   43
         Top             =   2400
         Visible         =   0   'False
         Width           =   3675
         _Version        =   65536
         _ExtentX        =   6482
         _ExtentY        =   1138
         _StockProps     =   14
         Caption         =   "A M B I E N T E"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         Begin VB.OptionButton OptAmbiente 
            Caption         =   "Produção"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   285
            Index           =   2
            Left            =   2280
            TabIndex        =   45
            Top             =   300
            Value           =   -1  'True
            Width           =   1365
         End
         Begin VB.OptionButton OptAmbiente 
            Caption         =   "Homologação/Teste"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   285
            Index           =   0
            Left            =   60
            TabIndex        =   44
            Top             =   300
            Width           =   2145
         End
      End
      Begin VB.Label LblUrl_Retorno 
         AutoSize        =   -1  'True
         Caption         =   "&URL Retorno :"
         Height          =   210
         Left            =   645
         TabIndex        =   19
         Top             =   3855
         Visible         =   0   'False
         Width           =   1005
      End
      Begin VB.Label LblUrl_S1250 
         AutoSize        =   -1  'True
         Caption         =   "&URL S1250 : "
         Height          =   210
         Left            =   660
         TabIndex        =   21
         Top             =   4200
         Visible         =   0   'False
         Width           =   945
      End
      Begin VB.Label LblTipoMovimento 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo Movimento do Funrural :"
         Height          =   210
         Left            =   4410
         TabIndex        =   6
         Top             =   1200
         Width           =   2070
      End
      Begin VB.Label LblTipoMovimentoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   7125
         TabIndex        =   8
         Top             =   1200
         Width           =   3900
      End
      Begin VB.Label LblRat 
         AutoSize        =   -1  'True
         Caption         =   "RAT – Risco Ambiental do Trabalhador :"
         Height          =   210
         Index           =   3
         Left            =   4410
         TabIndex        =   9
         Top             =   1605
         Width           =   2880
      End
      Begin VB.Label LblRatPer 
         AutoSize        =   -1  'True
         Caption         =   "%"
         Height          =   210
         Left            =   10710
         TabIndex        =   11
         Top             =   1600
         Width           =   150
      End
      Begin VB.Label LblSenar 
         AutoSize        =   -1  'True
         Caption         =   "SENAR – Serviço Nacional de Aprendizagem Rural :"
         Height          =   210
         Index           =   0
         Left            =   4410
         TabIndex        =   12
         Top             =   2000
         Width           =   3750
      End
      Begin VB.Label LblSenarPer 
         AutoSize        =   -1  'True
         Caption         =   "%"
         Height          =   210
         Left            =   10710
         TabIndex        =   14
         Top             =   2000
         Width           =   150
      End
      Begin VB.Label LblMens 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "S1250-AQ.PRODUÇÃO RURAL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4890
         TabIndex        =   5
         Top             =   540
         Width           =   5850
      End
      Begin VB.Label LblRecibo 
         AutoSize        =   -1  'True
         Caption         =   "&Recibo :"
         Height          =   210
         Left            =   100
         TabIndex        =   36
         Top             =   1770
         Visible         =   0   'False
         Width           =   585
      End
      Begin VB.Image Image2 
         Height          =   405
         Left            =   2370
         Picture         =   "FrmESocialS1250.frx":156C
         Top             =   5820
         Width           =   7485
      End
      Begin VB.Image CmdLocalizar 
         Height          =   435
         Left            =   10140
         Picture         =   "FrmESocialS1250.frx":2D15
         Stretch         =   -1  'True
         ToolTipText     =   "Localizar Arquivos"
         Top             =   3030
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label LblArquivo 
         AutoSize        =   -1  'True
         Caption         =   "&Arquivo  (Caminho e Nome) :"
         Height          =   210
         Left            =   650
         TabIndex        =   15
         Top             =   3100
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1260
         Left            =   660
         Picture         =   "FrmESocialS1250.frx":35DF
         Stretch         =   -1  'True
         Top             =   390
         Width           =   2670
      End
      Begin VB.Label LblUrl_Lote 
         AutoSize        =   -1  'True
         Caption         =   "&URL Lote : "
         Height          =   210
         Left            =   650
         TabIndex        =   17
         Top             =   3500
         Visible         =   0   'False
         Width           =   795
      End
   End
End
Attribute VB_Name = "FrmESocialS1250"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim PrivateKey As String
Dim CertificadoVx509  As String
Dim Sequencial As String
Dim Ambiente  As String
Dim Url_Lote As String
Dim MovimentoOk As Boolean
Dim XmlBuffer As Integer
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    FraRetificado.BorderStyle = 0
    OptRetificado(0).Value = True
    '****************************************************************************************************************************
    On Error Resume Next
    MkDir "F:\Integrado"
    MkDir "F:\Integrado\" + CaminhoOracle
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro"
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro\ESocial"
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro\ESocial\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM")
    MkDir "F:\Integrado\" + CaminhoOracle + "\Livro\ESocial\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    MkDir "F:\Sped"
    MkDir "F:\Sped\Esocial"
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(MDataAnt(TblWorkEmp("Data")))
    TxtDataTermino = MDataUlt(MDataAnt(TblWorkEmp("Data")))
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ESocial_Url"
    Set TblConsUrl = AbreTabela.SqlSELECT(SQL)
    If TblConsUrl.EOF Then
        SQL = " INSERT INTO ESocial_Url (Url_Lote) " + Chr(13)
        SQL = SQL + " SELECT NULL FROM DUAL"
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblConsUrl = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ESocial_Url"
    Set TblConsUrl = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    TxtUrl_Lote = MNull(TblConsUrl("Url_Lote"))
    TxtUrl_Retorno = MNull(TblConsUrl("Url_Retorno"))
    TxtUrl_S1250 = MNull(TblConsUrl("Url_S1250"))
    TxtTipoMovimento = MNull(TblConsUrl("TipoMovimento")): DescricaoTipoMovimento
    TxtRat = MVal(TblConsUrl("Rat")): MascTip = "9#,##": MascCpo = TxtRat: Mascara: TxtRat = MascRet
    TxtSenar = MVal(TblConsUrl("Senar")): MascTip = "9#,##": MascCpo = TxtSenar: Mascara: TxtSenar = MascRet
    '****************************************************************************************************************************
    Set TblConsUrl = Nothing
    '****************************************************************************************************************************
    If TxtUrl_Lote = "" Then
       TxtUrl_Lote = "https://webservices.envio.esocial.gov.br/servicos/empregador/enviarloteeventos/WsEnviarLoteEventos.svc"
        SQL = " UPDATE ESocial_Url SET" + Chr(13)
        SQL = SQL + " Url_Lote = " + MSqlStr(TxtUrl_Lote)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If TxtUrl_Retorno = "" Then
       TxtUrl_Retorno = "https://webservices.consulta.esocial.gov.br/servicos/empregador/consultarloteeventos/WsConsultarLoteEventos.svc"
        SQL = " UPDATE ESocial_Url SET" + Chr(13)
        SQL = SQL + " Url_Retorno = " + MSqlStr(TxtUrl_Retorno)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    If TxtUrl_S1250 = "" Then
        TxtUrl_S1250 = "http://www.esocial.gov.br/schema/evt/evtAqProd/v02_05_00"
        SQL = " UPDATE ESocial_Url SET" + Chr(13)
        SQL = SQL + " Url_S1250 = " + MSqlStr(TxtUrl_S1250)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    FraRecibo.Top = 2400
    FraRecibo.Left = 60
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    FraLista.Top = 2400
    FraLista.Left = 60
    FraLista.Visible = False
    '****************************************************************************************************************************
    OptAmbiente(2).Value = True
    Ambiente = "1"
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT EmpCertificado" + Chr(13)
    SQL = SQL + " FROM LivCadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If MNull(TblCons("EmpCertificado")) = "" Then
       MsgBox "Obrigatório Informar a" + Chr(13) + "Empresa do Certificado", vbExclamation, "Atenção !!!"
       FrmLivCadEmpresa.Show
       Unload Me
    End If
    Set TblCons = nothin
    '****************************************************************************************************************************
End Sub
'*******************************************************************************************************************************
Private Sub TxtUrl_Lote_GotFocus()
    TxtUrl_Lote.SelStart = 0
    TxtUrl_Lote.SelLength = Len(TxtUrl_Lote)
    TxtUrl_Lote.BackColor = &H80000016
End Sub
Private Sub TxtUrl_Lote_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtUrl_Lote_LostFocus()
    TxtUrl_Lote.BackColor = &H80000005
    SQL = " UPDATE ESocial_Url SET" + Chr(13)
    SQL = SQL + " Url_Lote = " + MSqlStr(TxtUrl_Lote)
    AbreTabela.SqlSELECT (SQL)
End Sub
'*******************************************************************************************************************************
Private Sub TxtUrl_Retorno_GotFocus()
    TxtUrl_Retorno.SelStart = 0
    TxtUrl_Retorno.SelLength = Len(TxtUrl_Retorno)
    TxtUrl_Retorno.BackColor = &H80000016
End Sub
Private Sub TxtUrl_Retorno_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
End Sub
Private Sub TxtUrl_Retorno_LostFocus()
    TxtUrl_Retorno.BackColor = &H80000005
    SQL = " UPDATE ESocial_Url SET" + Chr(13)
    SQL = SQL + " Url_Retorno = " + MSqlStr(TxtUrl_Retorno)
    AbreTabela.SqlSELECT (SQL)
End Sub
'*******************************************************************************************************************************
Private Sub TxtUrl_S1250_GotFocus()
    TxtUrl_S1250.SelStart = 0
    TxtUrl_S1250.SelLength = Len(TxtUrl_S1250)
    TxtUrl_S1250.BackColor = &H80000016
End Sub
Private Sub TxtUrl_S1250_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdGerarValidar.SetFocus: Exit Sub
End Sub
Private Sub TxtUrl_S1250_LostFocus()
    TxtUrl_S1250.BackColor = &H80000005
    SQL = " UPDATE ESocial_Url SET" + Chr(13)
    SQL = SQL + " Url_S1250 = " + MSqlStr(TxtUrl_S1250)
    AbreTabela.SqlSELECT (SQL)
End Sub
'*******************************************************************************************************************************
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdImportar.SetFocus: Exit Sub
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
End Sub
Private Sub TxtDataInicio_GotFocus()
    TxtDataInicio.SelStart = 0
    TxtDataInicio.SelLength = Len(TxtDataInicio)
    TxtDataInicio.BackColor = &H80000016
End Sub
Private Sub TxtDataInicio_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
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
        If OptRetificado(1).Value = True Then
            CmdListar_Click
        End If
    End If
End Sub
Private Sub TxtDataTermino_GotFocus()
    TxtDataTermino.SelStart = 0
    TxtDataTermino.SelLength = Len(TxtDataTermino)
    TxtDataTermino.BackColor = &H80000016
End Sub
Private Sub TxtDataTermino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataTermino_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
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
        If OptRetificado(1).Value = True Then
           CmdListar_Click
        End If
    End If
End Sub
Private Sub TxtRecibo_GotFocus()
    TxtRecibo.SelStart = 0
    TxtRecibo.SelLength = Len(TxtRecibo)
    TxtRecibo.BackColor = &H80000016
End Sub
Private Sub TxtRecibo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRecibo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(Chr(KeyAscii))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("-") Or KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRecibo_LostFocus()
    TxtRecibo.BackColor = &H80000005
End Sub
'********************************************************************************************************************************
Private Sub Lista_Click()
    '****************************************************************************************************************************
    LblTitRecibo = ""
    LblTitRecibo = LblTitRecibo + MCenterSt("PROTOCOLO ENVIO", 30) + " "
    LblTitRecibo = LblTitRecibo + "EE" + " "
    LblTitRecibo = LblTitRecibo + MCenterSt("CHAVE ACESSO", 36) + " "
    LblTitRecibo = LblTitRecibo + MCenterSt("PERÍODO", 17) + " "
    LblTitRecibo = LblTitRecibo + MCenterSt("TRANSMISSÃO", 14) + " "
    '****************************************************************************************************************************
    FraRecibo.Visible = True
    '****************************************************************************************************************************
    ListaRecibo.Clear
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Registro ," + Chr(13)
    SQL = SQL + " Empresa ," + Chr(13)
    SQL = SQL + " ChaveAcesso ," + Chr(13)
    SQL = SQL + " DataInicio ," + Chr(13)
    SQL = SQL + " DataTermino ," + Chr(13)
    SQL = SQL + " TO_CHAR(DataHoraTransmissao,'DD/MM/RR-HH24:MI') AS Transmissao," + Chr(13)
    SQL = SQL + " ProtocoloEnvio " + Chr(13)
    SQL = SQL + " FROM ESocial" + Chr(13)
    SQL = SQL + " WHERE Registro =" + MSqlStr(UCase(Replace(Lista.List(Lista.ListIndex), "-", ""))) + Chr(13)
    SQL = SQL + " AND   ProtocoloEnvio IS NOT NULL" + Chr(13)
    SQL = SQL + " AND   (Registro,ProtocoloEnvio) NOT IN (SELECT NVL(RegistroOrigem,'XX'),NVL(ProtocoloEnvioOrigem,'XX') FROM ESocial WHERE Registro = 'R9000' AND PROTOCOLOENVIO IS NOT NULL)" + Chr(13)
    SQL = SQL + " ORDER BY DataHoraTransmissao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + MLeftSt(TblCons("ProtocoloEnvio"), 30) + " "
            Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
            Ms = Ms + MLeftSt(TblCons("ChaveAcesso"), 36) + " "
            Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YY") + "-" + Format(TblCons("DataTermino"), "DD/MM/YY") + " "
            Ms = Ms + TblCons("Transmissao") + " "
            ListaRecibo.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If ListaRecibo.ListCount = 0 Then
        '************************************************************************************************************************
        TxtRecibo = ""
        TxtRecibo.Visible = True
        '************************************************************************************************************************
        FraRecibo.Visible = False
        '************************************************************************************************************************
    Else
        '************************************************************************************************************************
        ListaRecibo.SetFocus
        '************************************************************************************************************************
    End If
End Sub
'********************************************************************************************************************************
Private Sub ListaRecibo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        ListaRecibo_DblClick
        Exit Sub
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        FraRecibo.Visible = False
        Exit Sub
    End If
End Sub
'********************************************************************************************************************************
Private Sub ListaRecibo_DblClick()
    Recibo = ListaRecibo.List(ListaRecibo.ListIndex)
    TxtRecibo = Trim(Left(Recibo, 30))
    TxtDataInicio = Mid(Recibo, 72, 6) + "20" + Mid(Recibo, 78, 2)
    TxtDataTermino = Mid(Recibo, 81, 6) + "20" + Mid(Recibo, 87, 2)
    '****************************************************************************************************************************
    TxtRecibo.Visible = True
    '****************************************************************************************************************************
    FraRecibo.Visible = False
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub ChkS1250_Click()
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    ChkR5011.Value = 0
    ChkR9000.Value = 0
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then ListaLista.Clear: FraLista.Visible = True: CmdListar_Click Else FraLista.Visible = False
    '****************************************************************************************************************************
    OptRetificado(1).Visible = True
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If OptRetificado(0).Value = True Or OptRetificado(2).Value = True Then
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
    Else
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
    End If
    '****************************************************************************************************************************
    If ChkS1250.Value = 1 Then
       FraS1250.Visible = True
    Else
       FraS1250.Visible = False
       OptS1250(0).Value = True
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
          ChkS1250.Value = 0
          ChkR2010.Value = 1
          ChkR2070.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
          Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Or OptRetificado(2).Value = True Then
       If ChkS1250.Value = 1 Then
          ChkR2010.Value = 0
          ChkR2070.Value = 0
          ChkR2098.Value = 0
          ChkR2099.Value = 0
          ChkR5001.Value = 0
          ChkR5011.Value = 0
          ChkR9000.Value = 0
       End If
    End If
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Private Sub OptRetificado_Click(Index As Integer)
    '****************************************************************************************************************************
    FraLista.Visible = False
    FraRecibo.Visible = False
    '****************************************************************************************************************************
    TxtRecibo = ""
    '****************************************************************************************************************************
    If Index = 0 Or Index = 2 Then
        ListaLista.ToolTipText = "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
        TxtRecibo = ""
        LblRecibo.Visible = False
        TxtRecibo.Visible = False
   End If
   If Index = 1 Then
        ListaLista.ToolTipText = "Enter ou Duplo Click para Enviar - [Esc] para Sair"
        ListaLista.Clear
        FraLista.Visible = True
        CmdListar_Click
        LblRecibo.Visible = True
        TxtRecibo.Visible = True
        TxtRecibo.SetFocus
    End If
    If Index = 0 Or Index = 1 Then
        LblUrl_Lote.Visible = True
        TxtUrl_Lote.Visible = True
        CmdGerarValidar.Enabled = True
        CmdListar.Enabled = True
    End If
    If Index = 2 Then
        LblUrl_Lote.Visible = False
        TxtUrl_Lote.Visible = False
        CmdGerarValidar.Enabled = False
        CmdListar.Enabled = True
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdLocalizar_Click()
    Dim Barra As String
   '****************************************************************************************************************************
    On Error GoTo 1000
    TipArq = "Xml"
    CamArq = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\ESocial\Empresa" + TblWorkEmp("Empresa"), 1)
    '****************************************************************************************************************************
    CdlAbrir.InitDir = GetSetting(appname:=App.Title, section:="ArqXml", Key:=TipArq, Default:=CamArq)
    CdlAbrir.Filter = "Arquivos Xml (*." + TipArq + ") | " + "*." + TipArq + ""
    CdlAbrir.FileName = ""
    CdlAbrir.ShowOpen
    '****************************************************************************************************************************
    NomArq = CdlAbrir.FileName
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then Exit For
    Next A
    SaveSetting appname:=App.Title, section:="ArqXml", Key:=TipArq, setting:=Left(NomArq, A)
    '****************************************************************************************************************************
    If Len(NomArq) = 0 Then TxtArquivo.SetFocus: Exit Sub
    '****************************************************************************************************************************
    PROGRAMA = Mid(NomArq, A)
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
    TxtArquivo = NomArq
1000
    CmdImportar.SetFocus
End Sub
Private Sub CmdGerarValidar_Click()
    '****************************************************************************************************************************
    Sequencial = "00001"
    '****************************************************************************************************************************
    If TxtRecibo.Visible = True And TxtRecibo = "" Then
       MsgBox "Informe o Recibo...", vbInformation, "Atenção !!!"
       TxtRecibo.SetFocus
       Exit Sub
    End If
    '****************************************************************************************************************************
    MovimentoOk = True
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ESocialGemsTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ESocialGemsTmp AS SELECT * FROM ESocialGems WHERE 1 = 2"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    TxtArquivo = MMsn("F:\Integrado\" + CaminhoOracle + "\Livro\ESocial\MesAno" + Format(TblWorkEmp("Data"), "YYYY_MM") + "\Empresa" + TblWorkEmp("Empresa") + "\S1250.XML", 1)
    '****************************************************************************************************************************
    '***************************************** GERAR S1250 **********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT  SUM (ValorContabil) AS ValorContabil" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT G.Registro , " + Chr(13)
    SQL = SQL + "              F.FisJur , " + Chr(13)
    SQL = SQL + "              F.CnpjCpf , " + Chr(13)
    SQL = SQL + "              G.ValorContabil , " + Chr(13)
    SQL = SQL + "              D.Valor AS ValorFunRural , " + Chr(13)
    SQL = SQL + "              G.DocumentoSerie , " + Chr(13)
    SQL = SQL + "              G.Documento , " + Chr(13)
    SQL = SQL + "              G.DocumentoData" + Chr(13)
    SQL = SQL + "       FROM   EstGems G , " + Chr(13)
    SQL = SQL + "              EstGemsDesc D , " + Chr(13)
    SQL = SQL + "              CadFornecedor F" + Chr(13)
    SQL = SQL + "       WHERE  G.Registro = D.Registro (+)" + Chr(13)
    SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + "       AND    G.TipoGems = '1'" + Chr(13)
    SQL = SQL + "       AND    F.Tipo = '11'" + Chr(13)
    SQL = SQL + "       AND    D.TipoMovimento = " + MSqlStr(TxtTipoMovimento) + Chr(13)
    SQL = SQL + "       AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    Set TblConsEventoTotal = AbreTabela.SqlSELECT(SQL)
    ValorContabilTotal = MVal(TblConsEventoTotal(0))
    Set TblConsEventoTotal = Nothing
    '****************************************************************************************************************************
    If ValorContabilTotal = 0 Then
       MsgBox "Não Existem Notas de Produtores" + Chr(13) + "com valores de Funrural a serem" + Chr(13) + "gerados no período selecionado.", vbInformation, "Atenção !!!"
       Exit Sub
    End If
    '****************************************************************************************************************************
    S1250
    '****************************************************************************************************************************
    If MovimentoOk = True Then
       MsgBox "Gerado com Sucesso !!!", , "Atenção !!!"
    End If
    '****************************************************************************************************************************
    TxtDataInicio = MDataPri(MDataAnt(TblWorkEmp("Data")))
    TxtDataTermino = MDataUlt(MDataAnt(TblWorkEmp("Data")))
    '****************************************************************************************************************************

End Sub
Private Sub S1250()
    Dim Zerar                                                                  As Boolean
    '****************************************************************************************************************************
    Zerar = False
    '****************************************************************************************************************************
    If OptAmbiente(0) = True Then
        Me.Hide
        Msg = MsgBox("Zerar Base de Teste na Receita ???", vbQuestion + vbYesNo, "Atenção !!!")
        Me.Show: DoEvents
        '************************************************************************************************************************
        If Msg = vbYes Then
            Zerar = True
        End If
    End If
    '****************************************************************************************************************************
    Dim id                                                                     As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Matriz FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpresaMtz = AbreTabela.SqlSELECT(SQL)
    Matriz = TblConsEmpresaMtz("Matriz")
    Set TblConsEmpresaMtz = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(Matriz)
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM LivCadEmpresa  WHERE Codigo =" + MSqlStr(Matriz)
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    RegApur = TblConsLivEmpresa("RegApur")
    '****************************************************************************************************************************
    SQL = "SELECT * FROM ContContador WHERE Empresa = " + MSqlStr(Matriz)
    Set TblConsContador = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Contabilista = TblConsContador("Contabilista")
    ContabilistaCnpjCpf = TblConsContador("CnpjCpf")
    ContabilistaFone = PFormat(TblConsContador("Fone"), "9999999999999")
    ContabilistaEmail = TblConsContador("Email")
    '****************************************************************************************************************************
    SoftHouse = "SUPERA TECNOLOGIA EM GESTAO EMPRESARIAL LTDA"
    SoftHouseCnpjCpf = "06041356000150"
    SoftHouseDiretor = "ADRIANO PERES BERNARDES"
    SoftHouseFone = "1635146900"
    SoftHouseEmail = "adm@simus.com.br"
    '****************************************************************************************************************************
    MXmlOpen TxtArquivo
    '****************************************************************************************************************************
    TipoMovimento = TxtTipoMovimento
    '****************************************************************************************************************************
    MXml "<?xml version=" + MChrStr("1.0") + " encoding=" + MChrStr("utf-8") + "?" + ">"
    MXml "<eSocial xmlns=" + MChrStr("http://www.esocial.gov.br/schema/lote/eventos/envio/v1_1_1") + ">"
    MXml "    <envioLoteEventos grupo=" + MChrStr("3") + ">"
    MXml "    <ideEmpregador>"
    MXml "         <tpInsc>", "1", "</tpInsc>"                                                                                                      '1-Cnpj 2-Cpf
    MXml "         <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                                           'Somente Raiz
    MXml "    </ideEmpregador>"
    MXml "    <ideTransmissor>"
    MXml "         <tpInsc>", "1", "</tpInsc>"
    MXml "         <nrInsc>", PFormat(TblConsEmpresa("Cnpj"), "{##############}"), "</nrInsc>"
    MXml "    </ideTransmissor>"
    MXml "    <eventos>"
    '****************************************************************************************************************************
    id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + Sequencial 'Chave
    '****************************************************************************************************************************
    MXml "    <evento Id=" + MChrStr(id) + ">"
    MXml "        <eSocial xmlns=" + MChrStr(TxtUrl_S1250) + ">"
    MXml "                <evtAqProd Id=" + MChrStr(id) + ">"
    MXml "                    <ideEvento>"
    If OptRetificado(0).Value = True Then
        MXml "                        <indRetif>", "1", "</indRetif>"                                                                  '1-Original 2-Retificação
    Else
        MXml "                        <indRetif>", "2", "</indRetif>"
        MXml "                        <nrRecibo>", TxtRecibo, "</nrRecibo>"
    End If
    MXml "                        <indApuracao>", "1", "</indApuracao>"
    MXml "                        <perApur>", Format(TxtDataTermino, "YYYY-MM"), "</perApur>"
    MXml "                        <tpAmb>", Ambiente, "</tpAmb>"                                                                        '1-Prod 2-Restrito a Homologação
    MXml "                        <procEmi>", "1", "</procEmi>"                                                                         '1-Aplicativo Próprio 2-Apl.Governo
    If Zerar = False Then
        MXml "                        <verProc>", "9.04.07", "</verProc>"                                                               'Versão
    Else
        MXml "                        <verProc>", "RemoverAquisicoes", "</verProc>"
    End If
    MXml "                    </ideEvento>"
    MXml "                    <ideEmpregador>"
    MXml "                        <tpInsc>", "1", "</tpInsc>"
    MXml "                        <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                'Somente Raiz
    MXml "                    </ideEmpregador>"
    MXml "                    <infoAquisProd>"
    '****************************************************************************************************************************
    SQL = " SELECT DISTINCT G.Empresa" + Chr(13)
    SQL = SQL + " FROM   EstGems G," + Chr(13)
    SQL = SQL + "        EstGemsDesc D," + Chr(13)
    SQL = SQL + "        CadFornecedor F" + Chr(13)
    SQL = SQL + " WHERE  G.Registro = D.Registro(+)" + Chr(13)
    SQL = SQL + " AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
    SQL = SQL + " AND    G.TipoGems = '1'" + Chr(13)
    SQL = SQL + " AND    F.Tipo = '11'" + Chr(13)
    SQL = SQL + " AND    D.TipoMovimento = " + MSqlStr(TxtTipoMovimento) + Chr(13)
    SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
    SQL = SQL + " AND    G.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY G.Empresa"
    Set TblConsEventoEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEventoEmp.EOF) Then
        TblConsEventoEmp.MoveFirst
        While Not (TblConsEventoEmp.EOF)
            '********************************************************************************************************************
            SQL = " SELECT * FROM CadEmpresa WHERE Codigo  = " + MSqlStr(TblConsEventoEmp("Empresa")) + Chr(13)
            Set TblConsEmpresaEvento = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            Set TblConsEmpresaEvento = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsEmpresaEvento.EOF) Then
                '****************************************************************************************************************
                MXml "                         <ideEstabAdquir>"
                MXml "                             <tpInscAdq>", "1", "</tpInscAdq>"
                MXml "                             <nrInscAdq>" + PFormat(TblConsEmpresaEvento("Cnpj"), "{##############}") + "</nrInscAdq>"
                '****************************************************************************************************************
                TblConsEmpresaEvento.MoveFirst
                While Not (TblConsEmpresaEvento.EOF)
                    '************************************************************************************************************
                    SQL = " SELECT  SUM(ValorContabil)AS ValorContabil" + Chr(13)
                    SQL = SQL + " FROM(" + Chr(13)
                    SQL = SQL + "       SELECT G.Registro," + Chr(13)
                    SQL = SQL + "              F.FisJur," + Chr(13)
                    SQL = SQL + "              F.CnpjCpf," + Chr(13)
                    SQL = SQL + "              G.ValorContabil," + Chr(13)
                    SQL = SQL + "              D.Valor AS ValorFunRural," + Chr(13)
                    SQL = SQL + "              G.DocumentoSerie," + Chr(13)
                    SQL = SQL + "              G.Documento," + Chr(13)
                    SQL = SQL + "              G.DocumentoData" + Chr(13)
                    SQL = SQL + "       FROM   EstGems G," + Chr(13)
                    SQL = SQL + "              EstGemsDesc D," + Chr(13)
                    SQL = SQL + "              CadFornecedor F" + Chr(13)
                    SQL = SQL + "       WHERE  G.Registro = D.Registro(+)" + Chr(13)
                    SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                    SQL = SQL + "       AND    G.Empresa  = " + MSqlStr(TblConsEventoEmp("Empresa")) + Chr(13)
                    SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                    SQL = SQL + "       AND    G.TipoGems = '1'" + Chr(13)
                    SQL = SQL + "       AND    F.Tipo = '11'" + Chr(13)
                    SQL = SQL + "       AND    F.FisJur = 'F'" + Chr(13)
                    SQL = SQL + "       AND    D.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                    SQL = SQL + "       AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
                    SQL = SQL + ")" + Chr(13)
                    Set TblConsEventoTotal = AbreTabela.SqlSELECT(SQL)
                    ValorContabilTotal = MVal(TblConsEventoTotal(0))
                    Set TblConsEventoTotal = Nothing
                    '************************************************************************************************************
                    If ValorContabilTotal <> 0 Then
                        '********************************************************************************************************
                        ' MXml "                         <tpAquis>"
                        '********************************************************************************************************
                        ' MXml "                               <indAquis>", "2", "</indAquis>"
                        ' MXml "                               <vlrTotAquis>", Trim(PFormat(ValorContabilTotal, "{9999999#.##}")), "</vlrTotAquis>"
                        '********************************************************************************************************
                        XmlAtr = ""
                        XmlAtr = XmlAtr + " tpAquis"
                        XmlAtr = XmlAtr + " indAquis=" + MChrStr("1")
                        XmlAtr = XmlAtr + " vlrTotAquis=" + MChrStr(Trim(PFormat(ValorContabilTotal, "{9999999#.##}")))
                        MXml "                           <" + Trim(XmlAtr) + ">"
                        '********************************************************************************************************
                        SQL = " SELECT  CnpjCpf," + Chr(13)
                        SQL = SQL + "         SUM(ValorContabil)AS ValorContabil," + Chr(13)
                        SQL = SQL + "         SUM(ValorFunRural)AS ValorFunRural   " + Chr(13)
                        SQL = SQL + " FROM(" + Chr(13)
                        SQL = SQL + "       SELECT G.Registro," + Chr(13)
                        SQL = SQL + "              F.FisJur," + Chr(13)
                        SQL = SQL + "              F.CnpjCpf," + Chr(13)
                        SQL = SQL + "              G.ValorContabil," + Chr(13)
                        SQL = SQL + "              D.Valor AS ValorFunRural," + Chr(13)
                        SQL = SQL + "              G.DocumentoSerie," + Chr(13)
                        SQL = SQL + "              G.Documento," + Chr(13)
                        SQL = SQL + "              G.DocumentoData" + Chr(13)
                        SQL = SQL + "       FROM   EstGems G," + Chr(13)
                        SQL = SQL + "              EstGemsDesc D," + Chr(13)
                        SQL = SQL + "              CadFornecedor F" + Chr(13)
                        SQL = SQL + "       WHERE  G.Registro = D.Registro(+)" + Chr(13)
                        SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                        SQL = SQL + "       AND    G.Empresa  = " + MSqlStr(TblConsEventoEmp("Empresa"))
                        SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                        SQL = SQL + "       AND    G.TipoGems = '1'" + Chr(13)
                        SQL = SQL + "       AND    F.Tipo = '11'" + Chr(13)
                        SQL = SQL + "       AND    F.FisJur = 'F'" + Chr(13)
                        SQL = SQL + "       AND    D.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                        SQL = SQL + "       AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
                        SQL = SQL + ")" + Chr(13)
                        SQL = SQL + " GROUP BY CnpjCpf" + Chr(13)
                        SQL = SQL + " ORDER BY CnpjCpf" + Chr(13)
                        Set TblConsEvento = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsEvento.EOF) Then
                            TblConsEvento.MoveFirst
                            While Not (TblConsEvento.EOF)
                               ' MXml "                               <ideProdutor>"
                               ' MXml "                                   <tpInscProd>", "2", "</tpInscProd>"
                               ' MXml "                                   <nrInscProd>", PFormat(TblConsEvento("CnpjCpf"), "{###########}"), "</nrInscProd>"
                               ' MXml "                                   <vlrBruto>", Trim(PFormat(TblConsEvento("ValorContabil"), "{9999999#.##}")), "</vlrBruto>"
                               ' MXml "                                   <vrCPDescPR>", Trim(PFormat(TblConsEvento("ValorFunRural"), "{9999999#.##}")), "</vrCPDescPR>"
                               ' MXml "                                   <vrRatDescPR>", Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtRat) / 100, "{9999999#.##}")), "</vrRatDescPR>"
                               ' MXml "                                   <vrSenarDesc>", Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtSenar) / 100, "{9999999#.##}")), "</vrSenarDesc>"
                               ' MXml "                               </ideProdutor>"
                                '************************************************************************************************
                                XmlAtr = ""
                                XmlAtr = XmlAtr + " ideProdutor"
                                XmlAtr = XmlAtr + " tpInscProd=" + MChrStr("2")
                                XmlAtr = XmlAtr + " nrInscProd=" + MChrStr(PFormat(TblConsEvento("CnpjCpf"), "{###########}"))
                                XmlAtr = XmlAtr + " vlrBruto=" + MChrStr(Trim(PFormat(TblConsEvento("ValorContabil"), "{9999999#.##}")))
                                XmlAtr = XmlAtr + " vrCPDescPR=" + MChrStr(Trim(PFormat(TblConsEvento("ValorFunRural"), "{9999999#.##}")))
                                XmlAtr = XmlAtr + " vrRatDescPR=" + MChrStr(Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtRat) / 100, "{9999999#.##}")))
                                XmlAtr = XmlAtr + " vrSenarDesc=" + MChrStr(Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtSenar) / 100, "{9999999#.##}")))
                                XmlAtr = XmlAtr + " indOpcCP=" + MChrStr("1")
                                MXml "                               <" + Trim(XmlAtr) + ">"
                                '************************************************************************************************
                                MXml "                               </ideProdutor>"
                                '************************************************************************************************
                                TblConsEvento.MoveNext
                                '************************************************************************************************
                            Wend
                        End If
                        Set TblConsEvento = Nothing
                        '********************************************************************************************************
                        MXml "                         </tpAquis>"
                    End If
                    '************************************************************************************************************
                    SQL = " SELECT  SUM(ValorContabil)AS ValorContabil" + Chr(13)
                    SQL = SQL + " FROM(" + Chr(13)
                    SQL = SQL + "       SELECT G.Registro," + Chr(13)
                    SQL = SQL + "              F.FisJur," + Chr(13)
                    SQL = SQL + "              F.CnpjCpf," + Chr(13)
                    SQL = SQL + "              G.ValorContabil," + Chr(13)
                    SQL = SQL + "              D.Valor AS ValorFunRural," + Chr(13)
                    SQL = SQL + "              G.DocumentoSerie," + Chr(13)
                    SQL = SQL + "              G.Documento," + Chr(13)
                    SQL = SQL + "              G.DocumentoData" + Chr(13)
                    SQL = SQL + "       FROM   EstGems G," + Chr(13)
                    SQL = SQL + "              EstGemsDesc D," + Chr(13)
                    SQL = SQL + "              CadFornecedor F" + Chr(13)
                    SQL = SQL + "       WHERE  G.Registro = D.Registro(+)" + Chr(13)
                    SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                    SQL = SQL + "       AND    G.Empresa  = " + MSqlStr(TblConsEventoEmp("Empresa"))
                    SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                    SQL = SQL + "       AND    G.TipoGems = '1'" + Chr(13)
                    SQL = SQL + "       AND    F.Tipo = '11'" + Chr(13)
                    SQL = SQL + "       AND    F.FisJur = 'J'" + Chr(13)
                    SQL = SQL + "       AND    D.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                    SQL = SQL + "       AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
                    SQL = SQL + ")" + Chr(13)
                    Set TblConsEventoTotal = AbreTabela.SqlSELECT(SQL)
                    ValorContabilTotal = MVal(TblConsEventoTotal(0))
                    Set TblConsEventoTotal = Nothing
                    '************************************************************************************************************
                    If ValorContabilTotal <> 0 Then
                        '********************************************************************************************************
                       'MXml "               <tpAquis>"
                       ''********************************************************************************************************
                       'MXml "                    <indAquis>", "3", "</indAquis>"
                       'MXml "                    <vlrTotAquis>", Trim(PFormat(ValorContabilTotal, "{9999999#.##}")), "</vlrTotAquis>"
                       '********************************************************************************************************
                        XmlAtr = ""
                        XmlAtr = XmlAtr + " tpAquis"
                        XmlAtr = XmlAtr + " indAquis=" + MChrStr("3")
                        XmlAtr = XmlAtr + " vlrTotAquis=" + MChrStr(Trim(PFormat(ValorContabilTotal, "{9999999#.##}")))
                        MXml "               <" + Trim(XmlAtr) + ">"
                        '********************************************************************************************************
                        SQL = " SELECT  CnpjCpf," + Chr(13)
                        SQL = SQL + "         SUM(ValorContabil)AS ValorContabil," + Chr(13)
                        SQL = SQL + "         SUM(ValorFunRural)AS ValorFunRural   " + Chr(13)
                        SQL = SQL + " FROM(" + Chr(13)
                        SQL = SQL + "       SELECT G.Registro," + Chr(13)
                        SQL = SQL + "              F.FisJur," + Chr(13)
                        SQL = SQL + "              F.CnpjCpf," + Chr(13)
                        SQL = SQL + "              G.ValorContabil," + Chr(13)
                        SQL = SQL + "              D.Valor AS ValorFunRural," + Chr(13)
                        SQL = SQL + "              G.DocumentoSerie," + Chr(13)
                        SQL = SQL + "              G.Documento," + Chr(13)
                        SQL = SQL + "              G.DocumentoData" + Chr(13)
                        SQL = SQL + "       FROM   EstGems G," + Chr(13)
                        SQL = SQL + "              EstGemsDesc D," + Chr(13)
                        SQL = SQL + "              CadFornecedor F" + Chr(13)
                        SQL = SQL + "       WHERE  G.Registro = D.Registro(+)" + Chr(13)
                        SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                        SQL = SQL + "       AND    G.Empresa  = " + MSqlStr(TblConsEventoEmp("Empresa"))
                        SQL = SQL + "       AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                        SQL = SQL + "       AND    G.TipoGems = '1'" + Chr(13)
                        SQL = SQL + "       AND    F.Tipo = '11'" + Chr(13)
                        SQL = SQL + "       AND    F.FisJur = 'J'" + Chr(13)
                        SQL = SQL + "       AND    D.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                        SQL = SQL + "       AND    G.Data " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
                        SQL = SQL + "       AND    F.CnpjCpf NOT IN(SELECT D.Dados FROM Esocial S,EsocialDados D WHERE S.Id = D.Id AND S.Registro = 'S1250' AND D.Dados IS NOT NULL AND S.Empresa = " + MSqlStr(TblConsEventoEmp("Empresa")) + ")" + Chr(13)
                        SQL = SQL + ")" + Chr(13)
                        SQL = SQL + " GROUP BY CnpjCpf" + Chr(13)
                        SQL = SQL + " ORDER BY CnpjCpf" + Chr(13)
                        Set TblConsEvento = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsEvento.EOF) Then
                            TblConsEvento.MoveFirst
                            While Not (TblConsEvento.EOF)
                               ' MXml "                    <ideProdutor>"
                               ' MXml "                        <tpInscProd>", "1", "</tpInscProd>"
                               ' MXml "                        <nrInscProd>", PFormat(TblConsEvento("CnpjCpf"), "{##############}"), "</nrInscProd>"
                               ' MXml "                        <vlrBruto>", Trim(PFormat(TblConsEvento("ValorContabil"), "{9999999#.##}")), "</vlrBruto>"
                               ' MXml "                        <vrCPDescPR>", Trim(PFormat(TblConsEvento("ValorFunRural"), "{9999999#.##}")), "</vrCPDescPR>"
                               ' MXml "                        <vrRatDescPR>", Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtRat) / 100, "{9999999#.##}")), "</vrRatDescPR>"
                               ' MXml "                        <vrSenarDesc>", Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtSenar) / 100, "{9999999#.##}")), "</vrSenarDesc>"
                               '************************************************************************************************
                                XmlAtr = ""
                                XmlAtr = XmlAtr + " ideProdutor"
                                XmlAtr = XmlAtr + " tpInscProd=" + MChrStr("1")
                                XmlAtr = XmlAtr + " nrInscProd=" + MChrStr(PFormat(TblConsEvento("CnpjCpf"), "{##############}"))
                                XmlAtr = XmlAtr + " vlrBruto=" + MChrStr(Trim(PFormat(TblConsEvento("ValorContabil"), "{9999999#.##}")))
                                XmlAtr = XmlAtr + " vrCPDescPR=" + MChrStr(Trim(PFormat(TblConsEvento("ValorFunRural"), "{9999999#.##}")))
                                XmlAtr = XmlAtr + " vrRatDescPR=" + MChrStr(Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtRat) / 100, "{9999999#.##}")))
                                XmlAtr = XmlAtr + " vrSenarDesc=" + MChrStr(Trim(PFormat(TblConsEvento("ValorContabil") * MVal(TxtSenar) / 100, "{9999999#.##}")))
                                XmlAtr = XmlAtr + " indOpcCP=" + MChrStr("1")
                                MXml "                      <" + Trim(XmlAtr) + ">"
                                '************************************************************************************************
                                SQL = " SELECT G.Registro," + Chr(13)
                                SQL = SQL + "        F.FisJur," + Chr(13)
                                SQL = SQL + "        F.CnpjCpf," + Chr(13)
                                SQL = SQL + "        G.ValorContabil," + Chr(13)
                                SQL = SQL + "        D.Valor AS ValorFunRural," + Chr(13)
                                SQL = SQL + "        G.DocumentoSerie," + Chr(13)
                                SQL = SQL + "        G.Documento," + Chr(13)
                                SQL = SQL + "        G.DocumentoData" + Chr(13)
                                SQL = SQL + " FROM   EstGems G," + Chr(13)
                                SQL = SQL + "        EstGemsDesc D," + Chr(13)
                                SQL = SQL + "        CadFornecedor F" + Chr(13)
                                SQL = SQL + " WHERE  G.Registro = D.Registro(+)" + Chr(13)
                                SQL = SQL + " AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                                SQL = SQL + " AND    G.Empresa  = " + MSqlStr(TblConsEventoEmp("Empresa"))
                                SQL = SQL + " AND    G.DocumentoEmitente = F.Codigo" + Chr(13)
                                SQL = SQL + " AND    G.TipoGems = '1'" + Chr(13)
                                SQL = SQL + " AND    F.Tipo = '11'" + Chr(13)
                                SQL = SQL + " AND    F.FisJur = 'J'" + Chr(13)
                                SQL = SQL + " AND    D.TipoMovimento = " + MSqlStr(TipoMovimento) + Chr(13)
                                SQL = SQL + " AND    G.Data " + MSqlDatBt(TxtDataInicio, TxtDataTermino) + Chr(13)
                                SQL = SQL + " AND    F.CnpjCpf = " + MSqlStr(TblConsEvento("CnpjCpf")) + Chr(13)
                                SQL = SQL + " ORDER  BY G.DocumentoData," + Chr(13)
                                SQL = SQL + "           G.DocumentO" + Chr(13)
                                Set TblConsEventoDoc = AbreTabela.SqlSELECT(SQL)
                                If Not (TblConsEventoDoc.EOF) Then
                                    TblConsEventoDoc.MoveFirst
                                    While Not (TblConsEventoDoc.EOF)
                                        '****************************************************************************************
                                        ' MXml "                        <nfs>"
                                        ' MXml "                            <serie>", TblConsEventoDoc("DocumentoSerie"), "</serie>"
                                        ' MXml "                            <nrDocto>", TblConsEventoDoc("Documento"), "</nrDocto>"
                                        ' MXml "                            <dtEmisNF>", Format(TblConsEventoDoc("DocumentoData"), "YYYY-MM-DD"), "</dtEmisNF>"
                                        ' MXml "                            <vlrBruto>", Trim(PFormat(TblConsEventoDoc("ValorContabil"), "{9999999#.##}")), "</vlrBruto>"
                                        ' MXml "                            <vrCPDescPR>", Trim(PFormat(TblConsEventoDoc("ValorFunRural"), "{9999999#.##}")), "</vrCPDescPR>"
                                        ' MXml "                            <vrRatDescPR>", Trim(PFormat(TblConsEventoDoc("ValorContabil") * MVal(TxtRat) / 100, "{9999999#.##}")), "</vrRatDescPR>"
                                        ' MXml "                            <vrSenarDesc>", Trim(PFormat(TblConsEventoDoc("ValorContabil") * MVal(TxtSenar) / 100, "{9999999#.##}")), "</vrSenarDesc>"
                                        ' MXml "                        </nfs>"
                                        '****************************************************************************************
'''''''                                        XmlAtr = ""
'''''''                                        XmlAtr = XmlAtr + " nfs"
'''''''                                        XmlAtr = XmlAtr + " serie=" + MChrStr(TblConsEventoDoc("DocumentoSerie"))
'''''''                                        XmlAtr = XmlAtr + " nrDocto=" + MChrStr(TblConsEventoDoc("Documento"))
'''''''                                        XmlAtr = XmlAtr + " dtEmisNF=" + MChrStr(Format(TblConsEventoDoc("DocumentoData"), "YYYY-MM-DD"))
'''''''                                        XmlAtr = XmlAtr + " vlrBruto=" + MChrStr(Trim(PFormat(TblConsEventoDoc("ValorContabil"), "{9999999#.##}")))
'''''''                                        XmlAtr = XmlAtr + " vrCPDescPR=" + MChrStr(Trim(PFormat(TblConsEventoDoc("ValorFunRural"), "{9999999#.##}")))
'''''''                                        XmlAtr = XmlAtr + " vrRatDescPR=" + MChrStr(Trim(PFormat(TblConsEventoDoc("ValorContabil") * MVal(TxtRat) / 100, "{9999999#.##}")))
'''''''                                        XmlAtr = XmlAtr + " vrSenarDesc=" + MChrStr(Trim(PFormat(TblConsEventoDoc("ValorContabil") * MVal(TxtSenar) / 100, "{9999999#.##}")))
'''''''                                        MXml "                          <" + Trim(XmlAtr) + "/>"
                                        '****************************************************************************************

                                        '****************************************************************************************
                                        '****************************************************************************************
                                        TblConsEventoDoc.MoveNext
                                        '****************************************************************************************
                                        '****************************************************************************************
                                        '****************************************************************************************
                                    Wend
                                End If
                                Set TblConsEventoDoc = Nothing
                                '************************************************************************************************
                                MXml "                    </ideProdutor>"
                                '************************************************************************************************
                                TblConsEvento.MoveNext
                                '************************************************************************************************
                            Wend
                        End If
                        Set TblConsEvento = Nothing
                        '********************************************************************************************************
                        MXml "                         </tpAquis>"
                    End If
                    '************************************************************************************************************
                    MXml "                      </ideEstabAdquir>"
                    '************************************************************************************************************
                    TblConsEmpresaEvento.MoveNext
                Wend
            End If
            '********************************************************************************************************************
            Set TblConsEmpresaEvento = Nothing
            '********************************************************************************************************************
            TblConsEventoEmp.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    '****************************************************************************************************************************
    Set TblConsEmpresaEvento = Nothing
    '****************************************************************************************************************************
    MXml "         </infoAquisProd>"
    MXml "       </evtAqProd>"
    MXml "     </eSocial>"
    MXml "    </evento>"
    MXml "   </eventos>"
    MXml "  </envioLoteEventos>"
    MXml "</eSocial>"
    '****************************************************************************************************************************
    MXmlClose
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsLivEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsContador = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "XmlAssinar.Xml"
    '****************************************************************************************************************************
    Open TxtArquivo For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, WW;
    Wend
    Print #100,
    Close #99
    Close #100
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Validar ArqTmpXml, "S1250", id
    '****************************************************************************************************************************
End Sub
Private Sub Validar(ByVal ArqTmpXml As String, ByVal Registro As String, ByVal ChaveAcesso As String)
    Dim Xml As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT NVL(EmpCertificado," + MSqlStr(TblWorkEmp("Empresa")) + ") AS EmpCertificado" + Chr(13)
    SQL = SQL + "  FROM LivCadEmpresa" + Chr(13)
    SQL = SQL + "  WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmpCertificado = AbreTabela.SqlSELECT(SQL)
    EmpCertificado = TblConsEmpCertificado("EmpCertificado")
    Set TblConsEmpCertificado = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Loja" + Chr(13)
    SQL = SQL + "  FROM VinculoEmpresa" + Chr(13)
    SQL = SQL + "  WHERE Codigo = " + MSqlStr(EmpCertificado)
    Set TblConsEmpCertificado = AbreTabela.SqlSELECT(SQL)
    EmpCertificado = TblConsEmpCertificado("Loja")
    Set TblConsEmpCertificado = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT L.Codigo" + Chr(13)
    SQL = SQL + "  FROM " + CaminhoSistemaTerceiros + ".Loja L, VinculoEmpresa V" + Chr(13)
    SQL = SQL + "  WHERE L.NumeroLoja = V.Empresa" + Chr(13)
    SQL = SQL + "  AND   V.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsLoja = AbreTabela.SqlSELECT(SQL)
    Loja = TblConsLoja("Codigo")
    Set TblConsLoja = Nothing
    '****************************************************************************************************************************
    Open ArqTmpXml For Input As #99
    Line Input #99, Xml
    Close
    '****************************************************************************************************************************
    id = PSqlRegTimer(12)
    '****************************************************************************************************************************
    SQL = "DELETE Xml"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Open "F:\Sped\Esocial\XML.XML" For Output As #33
    Print #33, Xml
    Close #33
    '****************************************************************************************************************************
   ' P_XML (Xml)
    Tab_Xlm_Write (Xml)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ESocial (" + Chr(13)
    SQL = SQL + "   Id                     ," + Chr(13)
    SQL = SQL + "   Empresa                ," + Chr(13)
    SQL = SQL + "   TpAmb                  ," + Chr(13)
    SQL = SQL + "   DataInicio             ," + Chr(13)
    SQL = SQL + "   DataTermino            ," + Chr(13)
    SQL = SQL + "   Registro               ," + Chr(13)
    SQL = SQL + "   Loja                   ," + Chr(13)
    SQL = SQL + "   LojaXml                ," + Chr(13)
    SQL = SQL + "   EmpCertificado         ," + Chr(13)
    SQL = SQL + "   ChaveAcesso            ," + Chr(13)
    SQL = SQL + "   Xml                    ," + Chr(13)
    SQL = SQL + "   Protocoloenvio         ," + Chr(13)
    SQL = SQL + "   Situacao               ," + Chr(13)
    SQL = SQL + "   XmlResultado           ," + Chr(13)
    SQL = SQL + "   CodigoResultado        ," + Chr(13)
    SQL = SQL + "   NumeroTentativasAcesso ," + Chr(13)
    SQL = SQL + "   DataHoraRecebimento    ," + Chr(13)
    SQL = SQL + "   DataHoraTransmissao    ," + Chr(13)
    SQL = SQL + "   MensagemResultado      ," + Chr(13)
    SQL = SQL + "   Certificado            ," + Chr(13)
    SQL = SQL + "   CertificadoServidor    ," + Chr(13)
    SQL = SQL + "   TipoAcao               ," + Chr(13)
    SQL = SQL + "   JustificativaEnvio     ," + Chr(13)
    SQL = SQL + "   ProtocoloRetorno       ," + Chr(13)
    SQL = SQL + "   Numlote                ," + Chr(13)
    SQL = SQL + "   VersaoLayOut           ," + Chr(13)
    SQL = SQL + "   Qtd_Maxtenta           ," + Chr(13)
    SQL = SQL + "   Tipo_Envio             ," + Chr(13)
    SQL = SQL + "   StatusEmail            ," + Chr(13)
    SQL = SQL + "   EmailDestinatario      ," + Chr(13)
    SQL = SQL + "   Mensagememail          ," + Chr(13)
    SQL = SQL + "   Assuntoemail           ," + Chr(13)
    SQL = SQL + "   ContaEmail             ," + Chr(13)
    SQL = SQL + "   Qtd_Maxtentaemail      ," + Chr(13)
    SQL = SQL + "   NumeroTentativasEmail  ," + Chr(13)
    SQL = SQL + "   Prioridade             ," + Chr(13)
    SQL = SQL + "   UrlComunicacao         ," + Chr(13)
    SQL = SQL + "   UrlComunicacaoRetorno  ," + Chr(13)
    SQL = SQL + "   ProtocoloEnvioOrigem   ," + Chr(13)
    SQL = SQL + "   RegistroOrigem         )" + Chr(13)
    SQL = SQL + "   VALUES                 (" + Chr(13)
    SQL = SQL + MSqlStr(id) + "," + Chr(13)                                                      ' Id
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                   ' Empresa
    SQL = SQL + MSqlNum(Ambiente) + "," + Chr(13)                                                ' TpAmb
    SQL = SQL + MSqlDat(TxtDataInicio) + "," + Chr(13)                                           ' DataInicio
    SQL = SQL + MSqlDat(TxtDataTermino) + "," + Chr(13)                                          ' DataTermino
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                                ' Registro
    SQL = SQL + MSqlNum(EmpCertificado) + "," + Chr(13)                                          ' Loja
    SQL = SQL + MSqlNum(Loja) + "," + Chr(13)                                                    ' LojaXml
    SQL = SQL + MSqlNum(EmpCertificado) + "," + Chr(13)                                          ' EmpCertificado
    SQL = SQL + MSqlStr(ChaveAcesso) + "," + Chr(13)                                             ' ChaveAcesso
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Xml
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Protocoloenvio
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' Situacao
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' XmlResultado
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' CodigoResultado
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' NumeroTentativasAcesso
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' DataHoraRecebimento
    SQL = SQL + "SYSDATE" + "," + Chr(13)                                                        ' DataHoraTransmissao
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' MensagemResultado
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Certificado
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' CertificadoServidor
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' TipoAcao
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' JustificativaEnvio
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' ProtocoloRetorno
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Numlote
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' VersaoLayOut
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Qtd_Maxtenta
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Tipo_Envio
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' StatusEmail
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' EmailDestinatario
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Mensagememail
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Assuntoemail
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' ContaEmail
    SQL = SQL + "NULL" + "," + Chr(13)                                                           ' Qtd_Maxtentaemail
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' NumeroTentativasEmail
    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                       ' Prioridade
    SQL = SQL + MSqlStr(TxtUrl_Lote) + "," + Chr(13)                                             ' UrlComunicacao
    SQL = SQL + MSqlStr(TxtUrl_Retorno) + "," + Chr(13)                                          ' UrlComunicacaoRetorno
    SQL = SQL + MSqlStr(ProtocoloEnvioOrigem) + "," + Chr(13)                                    ' ProtocoloEnvioOrigem
    SQL = SQL + MSqlStr(RegistroOrigem) + ")" + Chr(13)                                          ' RegistroOrigem
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE ESocial E SET" + Chr(13)
    SQL = SQL + " E.Xml = (SELECT X.Xml FROM Xml X)" + Chr(13)
    SQL = SQL + " WHERE E.ID = " + MSqlStr(id)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + "T" + UsuarioCodigo + "_ESocialGemsTmp SET" + Chr(13)
    SQL = SQL + " Id = " + MSqlStr(id)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO ESocialGems SELECT * FROM " + "T" + UsuarioCodigo + "_ESocialGemsTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    NewArq = Left(TxtArquivo, Len(TxtArquivo) - Len(MRight(TxtArquivo, "\")))
    Name TxtArquivo As id + ".Xml"
    '****************************************************************************************************************************
    Sequencial = PFormat(Sequencial + 1, "#####")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub

Private Sub CmdListar_Click()
    If OptRetificado(0).Value = True Or OptRetificado(1).Value = True Then
        '************************************************************************************************************************
        Registro = "("
        Registro = Registro + MSqlStr("S1250") + ","
        Registro = Left(Registro, Len(Registro) - 1) + ")"
        '************************************************************************************************************************
        If Len(Registro) < 5 Then
            MsgBox "Selecione um Registro", vbInformation, "Atenção !!!"
            Exit Sub
        End If
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        LblTitLista = ""
        LblTitLista = LblTitLista + MCenterSt("RECIBO", 30) + " "
        LblTitLista = LblTitLista + "EE" + " "
        LblTitLista = LblTitLista + MCenterSt("CHAVE ACESSO", 36) + " "
        LblTitLista = LblTitLista + MCenterSt("PERÍODO", 17) + " "
        LblTitLista = LblTitLista + MCenterSt("TRANSMISSÃO", 14) + " "
        '************************************************************************************************************************
        FraLista.Visible = True: DoEvents
        '************************************************************************************************************************
        ListaLista.Clear
        '************************************************************************************************************************
        SQL = " SELECT Id," + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " ChaveAcesso," + Chr(13)
        SQL = SQL + " DataInicio," + Chr(13)
        SQL = SQL + " DataTermino," + Chr(13)
        SQL = SQL + " TO_CHAR(DataHoraTransmissao,'DD/MM/RR-HH24:MI') AS Transmissao," + Chr(13)
        SQL = SQL + " ProtocoloEnvio," + Chr(13)
        SQL = SQL + " FC_MOCOR_ENTRE(XmlResultado,'<nrRecibo>','</nrRecibo>') AS Recibo," + Chr(13)
        SQL = SQL + " Xml" + Chr(13)
        SQL = SQL + " FROM ESocial" + Chr(13)
        SQL = SQL + " WHERE Xml IS NOT NULL" + Chr(13)
        SQL = SQL + " AND Registro IN " + Registro + Chr(13)
        SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " ORDER BY Registro,Transmissao,ProtocoloEnvio"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '************************************************************************************************************************
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If TblCons("Registro") = "S1250" Then
                    Arq = PastaLinner + TblCons("Registro") + "_" + Replace(Replace(Replace(TblCons("Transmissao"), "/", ""), "-", ""), ":", "") + ".Xml"
                Else
                    Arq = PastaLinner + TblCons("Registro") + "_" + TblCons("ProtocoloEnvio") + ".Xml"
                End If
                Open Arq For Output As #1
                Print #1, TblCons("Xml")
                Close #1
                Ms = ""
                Ms = Ms + MLeftSt(TblCons("Recibo"), 30) + " "
                Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
                Ms = Ms + MLeftSt(TblCons("ChaveAcesso"), 36) + " "
                Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YY") + "-" + Format(TblCons("DataTermino"), "DD/MM/YY") + " "
               'Ms = Ms + TblCons("Transmissao") + " "
                If MNull(TblCons("Recibo")) <> "" Then
                   Ms = Ms + "  Sucesso..." + " "
                End If
                Ms = MLeftSt(Ms, 300) + Arq
                ListaLista.AddItem (Ms)
                TblCons.MoveNext
            Wend
        End If
        '************************************************************************************************************************
        Set TblCons = Nothing
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
    End If
    If OptRetificado(2).Value = True Then
            '********************************************************************************************************************
            Registro = "("
            Registro = Registro + MSqlStr("S1250") + ","
            Registro = Left(Registro, Len(Registro) - 1) + ")"
            '********************************************************************************************************************
            If Len(Registro) < 5 Then
                MsgBox "Selecione um Registro", vbInformation, "Atenção !!!"
                Exit Sub
            End If
            '********************************************************************************************************************
            Screen.MousePointer = vbHourglass
            '********************************************************************************************************************
            LblTitLista = ""
            LblTitLista = LblTitLista + MCenterSt("ID", 26) + " "
            LblTitLista = LblTitLista + "EE" + " "
            LblTitLista = LblTitLista + MCenterSt("CHAVE ACESSO", 36) + " "
            LblTitLista = LblTitLista + MCenterSt("PERÍODO", 17) + " "
            LblTitLista = LblTitLista + MCenterSt("TRANSMISSÃO", 14) + " "
            '********************************************************************************************************************
            FraLista.Visible = True: DoEvents
            '********************************************************************************************************************
            ListaLista.Clear
            '********************************************************************************************************************
            SQL = " SELECT Id," + Chr(13)
            SQL = SQL + "  Registro," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " ChaveAcesso," + Chr(13)
            SQL = SQL + " DataInicio," + Chr(13)
            SQL = SQL + " DataTermino," + Chr(13)
            SQL = SQL + " TO_CHAR(DataHoraRecebimento,'DD/MM/RR-HH24:MI')AS Recebimento," + Chr(13)
            SQL = SQL + " ProtocoloRetorno," + Chr(13)
            SQL = SQL + "  XmlResultado" + Chr(13)
            SQL = SQL + "  FROM ESocial" + Chr(13)
            SQL = SQL + "  WHERE(TO_CHAR(DataInicio,'MM/RRRR')= " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataInicio,'MM/RRRR')= " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR')= " + MSqlStr(Mid(TxtDataTermino, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR')= " + MSqlStr(Mid(TxtDataTermino, 4)) + ")" + Chr(13)
            SQL = SQL + "  AND XmlResultado IS NOT NULL" + Chr(13)
            SQL = SQL + "  AND Registro IN " + Registro + Chr(13)
            SQL = SQL + "  ORDER BY Registro,DataHoraRecebimento"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    Arq = PastaLinner + TblCons("Registro") + "_" + TblCons("Id") + ".Xml"
                    Open Arq For Output As #1
                    Print #1, TblCons("XmlResultado")
                    Close #1
                    Ms = ""
                    Ms = Ms + MLeftSt(TblCons("Id"), 26) + " "
                    Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
                    Ms = Ms + MLeftSt(TblCons("ChaveAcesso"), 36) + " "
                    Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YY") + "-" + Format(TblCons("DataTermino"), "DD/MM/YY") + " "
                    If MNull(TblCons("Recebimento")) = "" Then
                       Ms = Ms + "                " + " "
                    Else
                       Ms = Ms + TblCons("Recebimento") + " "
                    End If
                    Ms = MLeftSt(Ms, 300) + Arq
                    ListaLista.AddItem (Ms)
                    TblCons.MoveNext
                Wend
            End If
            '********************************************************************************************************************
            Set TblCons = Nothing
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
    End If
    '****************************************************************************************************************************
   ' ListaLista.SetFocus
    '****************************************************************************************************************************
End Sub

Private Sub ListaLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        ListaLista_DblClick
        Exit Sub
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        ListaLista.Clear
        FraLista.Visible = False
        On Error Resume Next
        ChkS1250.Value = 0
        ChkR2010.Value = 0
        ChkR2070.Value = 0
        ChkR2098.Value = 0
        ChkR2099.Value = 0
        ChkR5001.Value = 0
        ChkR5011.Value = 0
        ChkR9000.Value = 0
        OptRetificado(0).Value = True
        Exit Sub
    End If
End Sub
Private Sub ListaLista_Click()
    If OptRetificado(1).Value = True Then
        TxtRecibo = Trim(Mid(ListaLista.List(ListaLista.ListIndex), 1, 30))
    End If
End Sub
Private Sub ListaLista_DblClick()
    '****************************************************************************************************************************
    Dim Arq As String
    Dim Tipo As String
    Dim Ret As String
    Dim RetBusca As String
    '****************************************************************************************************************************
    Arq = Mid(ListaLista.List(ListaLista.ListIndex), 301)
    '****************************************************************************************************************************
    Tipo = Mid(Arq, Len(PastaLinner) + 1, 5)
    '****************************************************************************************************************************
    If OptRetificado(1).Value = True Then
        Msg = MsgBox("Confirmar o Envio ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
            CmdGerarValidar_Click
        End If
       Exit Sub
    End If
    '****************************************************************************************************************************
    If OptRetificado(2).Value = True Then
       Open Arq For Input As #1
       Line Input #1, WW
       If MNull(WW) = "" Or UCase(MNull(WW)) = "NULL" Then
            Me.Hide
            MsgBox "Arquivo de Retorno Vazio ...", vbInformation, "Atenção !!! Retorno ..."
            Me.Show: DoEvents
            Close 1
            Exit Sub
       End If
       '************************************************************************************************************************
       Pos = 1
       For A = 1 To 10
         If InStr(Pos, WW, "<descRetorno>") <> 0 Then
            Pos = InStr(Pos, WW, "<descRetorno>") + 1
         Else
            Exit For
         End If
       Next A
       Ret = ""
       RetBusca = MOcor_Entre(WW, "<descRetorno>", "</descRetorno>", Pos - 1)
       If RetBusca <> "" Then Ret = Ret + RetBusca
       RetBusca = MOcor_Entre(WW, "<dscResp>", "</dscResp>", Pos1)
       If RetBusca <> "" Then Ret = Ret + Chr(13) + Chr(13) + RetBusca
    '************************************************************************************************************************
       Close #1
       If Ret <> "" Then
            Me.Hide
            Msg = MsgBox(Ret + Chr(13) + Chr(13) + "Deseja visualizar o Xml ???", vbInformation + vbYesNo + vbDefaultButton2, "Atenção !!! Retorno ...")
            Me.Show: DoEvents
            If Msg = vbNo Then
               Exit Sub
            End If
       End If
    End If
    '****************************************************************************************************************************
    Open PastaLinner + "Xml.Bat" For Output As #1
    Print #1, "@Echo off"
    Print #1, "Cls"
    '****************************************************************************************************************************
    Print #1, Arq
    Print #1, "Exit"
    '****************************************************************************************************************************
    Close #1
    RetVal = Shell(PastaLinner + "Xml.Bat", vbMinimizedFocus)
    '****************************************************************************************************************************
End Sub
Private Sub CmdBrowser_Click()
    '****************************************************************************************************************************
    Registro = "("
    Registro = Registro + MSqlStr("S1250") + ","
    Registro = Left(Registro, Len(Registro) - 1) + ")"
    '****************************************************************************************************************************
    If Len(Registro) < 5 Then
       MsgBox "Selecione um Registro", vbInformation, "Atenção !!!"
       Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Empresa," + Chr(13)
    SQL = SQL + "  DataInicio,"
    SQL = SQL + "  DataTermino,"
    SQL = SQL + "  Registro,"
    SQL = SQL + "  TO_CHAR(DataHoraTransmissao,'DD/MM/RRRR HH24:MI:SS') AS DataHoraTransmissao," + Chr(13)
    SQL = SQL + "  Situacao," + Chr(13)
    SQL = SQL + "  CodigoResultado," + Chr(13)
    SQL = SQL + "  MensagemResultado," + Chr(13)
    SQL = SQL + "  MensagemResultado"
    SQL = SQL + "  FROM ESocial" + Chr(13)
    SQL = SQL + "  WHERE Registro IN " + Registro + Chr(13)
    SQL = SQL + "  AND   (TO_CHAR(DataInicio,'MM/RRRR') = " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataInicio,'MM/RRRR') = " + MSqlStr(Mid(TxtDataInicio, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR') = " + MSqlStr(Mid(TxtDataTermino, 4)) + " OR  TO_CHAR(DataTermino,'MM/RRRR') = " + MSqlStr(Mid(TxtDataTermino, 4)) + " )" + Chr(13)
    SQL = SQL + "  ORDER BY Empresa,Registro,DataHoraTransmissao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Arq = PastaLinner + "ESocialRet.Txt"
    Open Arq For Output As #1
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + TblCons("Empresa") + "  "
            Ms = Ms + TblCons("Registro") + "  "
            Ms = Ms + TblCons("DataHoraTransmissao") + "  "
            Ms = Ms + Format(TblCons("DataInicio"), "DD/MM/YYYY") + "  "
            Ms = Ms + Format(TblCons("DataTermino"), "DD/MM/YYYY") + "  "
            Ms = Ms + MLeftSt(TblCons("CodigoResultado"), 10) + "  "
            If TblCons("Situacao") = "1" Then
               Ms = Ms + "Enviado e Validado com Sucesso !!!"
            Else
               Ms = Ms + TblCons("MensagemResultado")
            End If
            Print #1, Ms
            '********************************************************************************************************************
            TblCons.MoveNext
            '********************************************************************************************************************
       Wend
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    RetVal = Shell("Notepad.Exe " + Arq, vbMaximizedFocus)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Public Function MLeftSp(Cpo As Variant) As Integer
    Dim LoopMLeftSp As Integer
    If IsNull(Cpo) Then
       MLeftSp = 0
    Else
        For LoopMLeftSp = 1 To Len(Cpo)
            If Mid(Cpo, LoopMLeftSp, 1) <> " " Then
               MLeftSp = LoopMLeftSp - 1
               Exit For
            End If
        Next LoopMLeftSp
    End If
End Function
'********************************************************************************************************************************
Public Function MXmlOpen(ByVal Arq As String)
    Dim FileNum As Integer
    FileNum = FreeFile
    Open Arq For Output As #FileNum
    XmlBuffer = FileNum
    XmlUltLinha = ""
End Function
'********************************************************************************************************************************
Public Function MXml(ByVal Tag As String, Optional ByVal Dado As String = "", Optional ByVal TagFechamento As String = "")
     Remark = (Trim(Tag))
     If Left(Remark, 1) = "'" Then Exit Function
     Dim FileNum As Integer
     FileNum = XmlBuffer
     If Dado = "" Then
        Print #FileNum, Tag
     Else
       'Dado = Trim(MChrDos(Dado, True))
        Dado = MChrDos(Dado, True)
        Print #FileNum, Tag + Dado + TagFechamento
     End If
End Function
'********************************************************************************************************************************
Public Function MXmlClose()
    Close XmlBuffer
End Function
'********************************************************************************************************************************
'********************************************************************************************************************************
Private Sub TxtTipoMovimento_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipoMovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        Transfer = "": FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtTipoMovimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipoMovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    If TxtCodigo <> "" Then MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
    DescricaoTipoMovimento
    '****************************************************************************************************************************
    SQL = " UPDATE ESocial_Url SET TipoMovimento = " + MSqlStr(TxtTipoMovimento)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub DescricaoTipoMovimento()
    If TxtTipoMovimento = "" Then LblTipoMovimentoDescricao.Caption = "": Exit Sub
    SQL = " SELECT * FROM CadTipoMovimento WHERE Codigo = " + MSqlStr(TxtTipoMovimento)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoMovimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipoMovimentoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtTipoMovimento <> "" Then
                MsgBox "Não Cadastrado Tipo de TipoMovimento", vbExclamation, "Atenção !!!"
                TxtTipoMovimento = ""
                TxtTipoMovimento.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtRat_GotFocus()
    TxtRat.SelStart = 0
    TxtRat.SelLength = Len(TxtRat)
    TxtRat.BackColor = &H80000016
End Sub
Private Sub TxtRat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRat_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRat_LostFocus()
    TxtRat.BackColor = &H80000005
    If Len(TxtRat) <> 0 Then
        MascTip = "9#,##": MascCpo = TxtRat: Mascara: TxtRat = MascRet
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE ESocial_Url SET Rat= " + MSqlNum(TxtRat)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub TxtSenar_GotFocus()
    TxtSenar.SelStart = 0
    TxtSenar.SelLength = Len(TxtSenar)
    TxtSenar.BackColor = &H80000016
End Sub
Private Sub TxtSenar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSenar_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtSenar_LostFocus()
    TxtSenar.BackColor = &H80000005
    If Len(TxtSenar) <> 0 Then
        MascTip = "9#,##": MascCpo = TxtSenar: Mascara: TxtSenar = MascRet
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE ESocial_Url SET Senar= " + MSqlNum(TxtSenar)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdSair_Click()
    Unload Me
End Sub
'********************************************************************************************************************************
'********************************************************************************************************************************


