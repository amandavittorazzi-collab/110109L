VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form FrmS1250 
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
   Icon            =   "FrmS1250.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11445
      Begin VB.Frame FraLista 
         Height          =   3450
         Left            =   10900
         TabIndex        =   15
         Top             =   4700
         Visible         =   0   'False
         Width           =   11355
         Begin VB.ListBox Lista 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2535
            Left            =   100
            TabIndex        =   17
            ToolTipText     =   "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
            Top             =   450
            Width           =   11085
         End
         Begin VB.CommandButton CmdListaSair 
            Height          =   375
            Left            =   5642
            Picture         =   "FrmS1250.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   19
            ToolTipText     =   "Sair"
            Top             =   3030
            Width           =   5542
         End
         Begin VB.CommandButton CmdListaGerar 
            Height          =   375
            Left            =   100
            Picture         =   "FrmS1250.frx":0E54
            Style           =   1  'Graphical
            TabIndex        =   18
            ToolTipText     =   "Selecionar e Gerar Consulta"
            Top             =   3030
            Width           =   5542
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
            TabIndex        =   16
            Top             =   230
            Width           =   11000
         End
      End
      Begin Threed.SSFrame FraTipo 
         Height          =   795
         Left            =   480
         TabIndex        =   2
         Top             =   2910
         Width           =   10515
         _Version        =   65536
         _ExtentX        =   18547
         _ExtentY        =   1402
         _StockProps     =   14
         Caption         =   "  T  I  P  O  "
         ForeColor       =   32768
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
         Font3D          =   2
         Begin VB.OptionButton OptTipo 
            Caption         =   "Gerados/Não Enviados"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   285
            Index           =   5
            Left            =   7680
            TabIndex        =   8
            Top             =   400
            Width           =   2700
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Listar"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000080FF&
            Height          =   285
            Index           =   4
            Left            =   6630
            TabIndex        =   7
            Top             =   400
            Width           =   1005
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Consultar Resultado "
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
            Index           =   3
            Left            =   4080
            TabIndex        =   6
            Top             =   400
            Width           =   2475
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Inclusão"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   285
            Index           =   0
            Left            =   120
            TabIndex        =   3
            Top             =   400
            Width           =   1155
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Alteração"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C000C0&
            Height          =   285
            Index           =   1
            Left            =   1380
            TabIndex        =   4
            Top             =   400
            Width           =   1300
         End
         Begin VB.OptionButton OptTipo 
            Caption         =   "Exclusão"
            BeginProperty Font 
               Name            =   "Calibri"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   285
            Index           =   2
            Left            =   2775
            TabIndex        =   5
            Top             =   400
            Width           =   1365
         End
      End
      Begin VB.CommandButton CmdBrowser 
         Caption         =   "&Transmitir pelo Uninfe"
         Height          =   1000
         Left            =   3180
         Picture         =   "FrmS1250.frx":13DE
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Transmitir pelo Uninfe"
         Top             =   4700
         Width           =   2500
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   3210
         TabIndex        =   10
         Top             =   4000
         Width           =   6840
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   8230
         Picture         =   "FrmS1250.frx":1CA8
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Sair"
         Top             =   4700
         Width           =   2500
      End
      Begin VB.CommandButton CmdListar 
         Caption         =   "&Listar"
         Height          =   1000
         Left            =   5700
         Picture         =   "FrmS1250.frx":1FB2
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Bloco de Notas"
         Top             =   4700
         Width           =   2500
      End
      Begin VB.CommandButton CmdImportar 
         Caption         =   "&Gerar"
         Height          =   1000
         Left            =   680
         Picture         =   "FrmS1250.frx":2640
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Gerar arquivo XML"
         Top             =   4700
         Width           =   2500
      End
      Begin MSComDlg.CommonDialog CdlAbrir 
         Left            =   30
         Top             =   5850
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         CancelError     =   -1  'True
      End
      Begin VB.Image Image2 
         Height          =   405
         Left            =   2000
         Picture         =   "FrmS1250.frx":294A
         Top             =   5800
         Width           =   7485
      End
      Begin VB.Image CmdLocalizar 
         Height          =   435
         Left            =   10140
         Picture         =   "FrmS1250.frx":40F3
         Stretch         =   -1  'True
         ToolTipText     =   "Localizar Arquivos"
         Top             =   3950
         Width           =   495
      End
      Begin VB.Label LblArquivo 
         AutoSize        =   -1  'True
         Caption         =   "&Caminho - Uninfe  :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   240
         Left            =   1200
         TabIndex        =   9
         Top             =   4000
         Width           =   1800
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
         Left            =   2850
         TabIndex        =   1
         Top             =   2370
         Width           =   5850
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2025
         Left            =   2280
         Picture         =   "FrmS1250.frx":49BD
         Top             =   360
         Width           =   6825
      End
   End
End
Attribute VB_Name = "FrmS1250"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Ambiente                                                                   As String
Dim Sequencia                                                                  As String
Dim SequenciaFinal                                                             As String
Dim Tipo                                                                       As String
Dim TipoDados                                                                  As Boolean
'*******************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    MkDir "F:\Integrado"
    MkDir "F:\Integrado\" + CaminhoOracle
    MkDir "F:\Integrado\" + CaminhoOracle + "\Folha"
    MkDir "F:\Integrado\" + CaminhoOracle + "\Folha\ESocial"
    MkDir "F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa")
    '****************************************************************************************************************************
 '   TxtArquivo = MMsn(Vinculo_Caminho("ESocial", "TxtArquivo", TblWorkEmp("Empresa"), "Ler", MMsn("F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa"), 1)))
    '****************************************************************************************************************************
    Ambiente = "1"
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Sequencia) AS Sequencia," + Chr(13)
    SQL = SQL + " MAX(SequenciaFinal) AS SequenciaFinal" + Chr(13)
    SQL = SQL + " FROM FpgESocial" + Chr(13)
    SQL = SQL + " WHERE Tipo = 'I'" + Chr(13)
    SQL = SQL + " AND   Ambiente = '1'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr("S1250") + Chr(13)
    Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
    Sequencia = PFormat(MVal(TblConsSeq("Sequencia")) + 1, "#####")
    SequenciaFinal = PFormat(MVal(TblConsSeq("SequenciaFinal")) + 1, "#####")
    Set TblConsSeq = Nothing
    If SequenciaFinal > Sequencia Then
        Sequencia = SequenciaFinal
    End If
    '****************************************************************************************************************************
    SequenciaFinal = Sequencia
    '****************************************************************************************************************************
    Arq = MMsn("F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa") + "\S1250_" + Sequencia + ".XML", 1)
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then
        CmdImportar.Enabled = False
        CmdBrowser.Enabled = True
    Else
        CmdImportar.Enabled = True
        CmdBrowser.Enabled = False
    End If
    '****************************************************************************************************************************
    OptTipo(0).Value = True
    '****************************************************************************************************************************
    FraLista.Left = 30
    FraLista.Top = 2850
    '****************************************************************************************************************************
    CarregaFpgEsocialDados
    '****************************************************************************************************************************
End Sub
'*******************************************************************************************************************************
Private Sub OptTipo_Click(Index As Integer)
    Tipo = Left(OptTipo(Index).Caption, 1)
    LblMens = "S1250-AQ.PRODUÇÃO RURAL - " + UCase(OptTipo(Index).Caption)
    If Index <> 4 Then
       CmdListar.Enabled = False
    Else
       CarregaFpgEsocialDados
       CmdListar.Enabled = True
    End If
    Lista.ToolTipText = "Enter ou Duplo Click para Selecionar - [Esc] para Sair"
    If Index = 3 Then Resultado: Lista.ToolTipText = "Enter ou Duplo Click para Selecionar e Gerar Consulta - [Esc] para Sair e Transmitir"
    If Index = 5 Then Gerados: Lista.ToolTipText = "Enter ou Duplo Click Excluir - [Esc] para Sair"
    '****************************************************************************************************************************
    CmdListaGerar.Visible = False
    CmdListaSair.Left = 100
    CmdListaSair.Width = 11085
    '****************************************************************************************************************************
    If Index = 3 Then
       CmdListaGerar.Visible = True
       CmdListaSair.Left = 5642
       CmdListaSair.Width = 5542
    End If
    '****************************************************************************************************************************
End Sub
'*******************************************************************************************************************************
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: CmdImportar.SetFocus: Exit Sub
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
    '****************************************************************************************************************************
    Call Vinculo_Caminho("ESocial", "TxtArquivo", TblWorkEmp("Empresa"), "Gravar", TxtArquivo)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdLocalizar_Click()
    '****************************************************************************************************************************
    CamFormulario = "ESocial"
    CamCaminho = "TxtArquivo"
    CamArquivo = ""
    CamTipo = "*.Xml"
    CamEmpresa = TblWorkEmp("Empresa")
    CamUsuario = ""
    '****************************************************************************************************************************
    Set CaminhoForm = Me
    '****************************************************************************************************************************
    TxtArquivo = ""
    FocoPoint = True
    Set Foco = Me.TxtArquivo
    FrmMnuCaminho.Show
End Sub
'********************************************************************************************************************************
Public Sub ComandoCaminho()
    CarregaCamArq
End Sub
Private Sub CarregaCamArq()
    '****************************************************************************************************************************
    Caminho = MMsn(TxtArquivo)
    '****************************************************************************************************************************
    TxtArquivo = Caminho
End Sub
'********************************************************************************************************************************
Private Sub CmdImportar_Click()
    '****************************************************************************************************************************
    Dim QtdEvt                                                                 As Integer
    Dim MsEvt                                                                  As String
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM  FpgCadFuncionario F,FpgMovRescisao R" + Chr(13)
    SQL = SQL + " WHERE F.Chapa = R.Chapa" + Chr(13)
    SQL = SQL + " AND   F.Empresa " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA", True, True) + Chr(13)
    SQL = SQL + " AND   R.RescisaoAviso = " + MsqlDat(TblWorkEmp("Data")) + Chr(13)
    Set TblConsEvt = AbreTabela.SqlSELECT(SQL)
    QtdEvt = TblConsEvt(0)
    Set TblConsEvt = Nothing
    '****************************************************************************************************************************
    If QtdEvt = 0 Then
        MsEvt = ""
        MsEvt = MsEvt + "Não Existe Eventos" + Chr(13)
        MsEvt = MsEvt + "para esta empresa" + Chr(13)
        MsEvt = MsEvt + "com Aviso Prévio" + Chr(13)
        MsEvt = MsEvt + "em " + Format(TblWorkEmp("Data"), "DD/MM/YYYY") + "..."
        '************************************************************************************************************************
        Me.Visible = False
        MsgBox MsEvt, vbInformation
        Me.Visible = True
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImportar.Enabled = False
    '****************************************************************************************************************************
    Dim Id                                                                     As String
    Dim QtdLote                                                                As Integer
    Dim WW                                                                     As String
    '****************************************************************************************************************************
    Dim EmpresaCabecaCnpj                                                      As String
    '****************************************************************************************************************************
    SQL = " SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA")) + Chr(13)
    Set TblConsEmpresaCabecaCnpj = AbreTabela.SqlSELECT(SQL)
    EmpresaCabecaCnpj = TblConsEmpresaCabecaCnpj("Cnpj")
    Set TblConsEmpresaCabecaCnpj = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MAX(Sequencia) AS Sequencia," + Chr(13)
    SQL = SQL + " MAX(SequenciaFinal) AS SequenciaFinal" + Chr(13)
    SQL = SQL + " FROM FpgESocial" + Chr(13)
    SQL = SQL + " WHERE Tipo = 'I'" + Chr(13)
    SQL = SQL + " AND   Ambiente = '1'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr("S1250") + Chr(13)
    Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
    Sequencia = PFormat(MVal(TblConsSeq("Sequencia")) + 1, "#####")
    SequenciaFinal = PFormat(MVal(TblConsSeq("SequenciaFinal")) + 1, "#####")
    Set TblConsSeq = Nothing
    If SequenciaFinal > Sequencia Then
       Sequencia = SequenciaFinal
    End If
    '****************************************************************************************************************************
    SequenciaFinal = Sequencia
    '****************************************************************************************************************************
    Arq = MMsn("F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa") + "\S1250_" + Sequencia + ".XML", 1)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT * FROM FpgCadEmpresa  WHERE Codigo =" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblConsFpgEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SequenciaFinal = Sequencia
    '****************************************************************************************************************************
    QtdLote = 0
    '****************************************************************************************************************************
    MXmlOpen Arq
    '****************************************************************************************************************************
    MXml "<?xml version=" + MChrStr("1.0") + " encoding=" + MChrStr("utf-8") + "?" + ">"
    MXml "<eSocial xmlns=" + MChrStr("http://www.esocial.gov.br/schema/lote/eventos/envio/v1_1_1") + ">"
    MXml "    <envioLoteEventos grupo=" + MChrStr("2") + ">"
    MXml "    <ideEmpregador>"
    MXml "         <tpInsc>", "1", "</tpInsc>"                                                                                                        '1-Cnpj 2-Cpf
    MXml "         <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                                               'Somente Raiz
    MXml "    </ideEmpregador>"
    MXml "    <ideTransmissor>"
    MXml "         <tpInsc>", "1", "</tpInsc>"
    MXml "         <nrInsc>", PFormat(EmpresaCabecaCnpj, "{##############}"), "</nrInsc>"
    MXml "    </ideTransmissor>"
    MXml "    <eventos>"
    '****************************************************************************************************************************
    '********************************************* INCLUSÃO *********************************************************************
    '****************************************************************************************************************************
    If OptTipo(0).Value = True Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " F.Chapa                                            AS Chapa," + Chr(13)
        SQL = SQL + " F.Empresa                                          AS Empresa," + Chr(13)
        SQL = SQL + " F.Cpf                                              AS Cpf," + Chr(13)
        SQL = SQL + " F.Pis                                              AS Nis," + Chr(13)
        SQL = SQL + " F.Nome                                             AS Nome," + Chr(13)
        SQL = SQL + " R.RescisaoAviso                                    AS RescisaoAviso," + Chr(13)
        SQL = SQL + " F.Rescisao                                         AS Rescisao," + Chr(13)
        SQL = SQL + " R.AvisoTipo                                        AS AvisoTipo" + Chr(13)
        SQL = SQL + " FROM FpgCadFuncionario F," + Chr(13)
        SQL = SQL + "      FpgMovRescisao    R" + Chr(13)
        SQL = SQL + " WHERE F.Chapa = R.Chapa" + Chr(13)
        SQL = SQL + " AND   R.RescisaoAviso = " + MsqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   F.Empresa " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA", True, True) + Chr(13)
        SQL = SQL + " AND   F.Chapa NOT IN(SELECT D.Dados FROM FpgEsocial S,FpgEsocialDados D WHERE S.Id = D.Id AND S.Registro = 'S1250' AND D.Dados IS NOT NULL AND S.Empresa " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA", True, True) + ")" + Chr(13)
        SQL = SQL + " ORDER BY F.Chapa" + Chr(13)
        Set TblConsEvento = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsEvento.EOF) Then
            TblConsEvento.MoveFirst
            While Not (TblConsEvento.EOF)
                '****************************************************************************************************************
                Id = "ID1" + Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8) + "000000" + Format(Date, "YYYYMMDD") + PFormat(Replace(CStr(Time), ":", ""), "{######}") + SequenciaFinal
                '****************************************************************************************************************
                MXml "        <evento Id=" + MChrStr(Id) + ">"
                MXml "            <eSocial xmlns=" + MChrStr("http://www.esocial.gov.br/schema/evt/evtAvPrevio/v02_04_02") + ">"
                MXml "                <evtAvPrevio Id=" + MChrStr(Id) + ">"
                MXml "                    <ideEvento>"
                MXml "                        <indRetif>", "1", "</indRetif>"                                                                         '1-Original 2-Retificação
                MXml "                        <tpAmb>", Ambiente, "</tpAmb>"                                                                          '1-Prod 2-Restrito a Homologação
                MXml "                        <procEmi>", "1", "</procEmi>"                                                                           '1-Aplicativo Próprio 2-Apl.Governo
                MXml "                        <verProc>", "Linner 1.0", "</verProc>"                                                                  'Versão
                MXml "                    </ideEvento>"
                MXml "                    <ideEmpregador>"
                MXml "                        <tpInsc>", "1", "</tpInsc>"
                MXml "                        <nrInsc>", Left(PFormat(TblConsEmpresa("Cnpj"), "{##############}"), 8), "</nrInsc>"                    'Somente Raiz
                MXml "                    </ideEmpregador>"
                MXml "                    <ideVinculo>"
                MXml "                        <cpfTrab>", PFormat(TblConsEvento("Cpf"), "{###########}"), "</cpfTrab>"
                MXml "                        <nisTrab>", PFormat(TblConsEvento("Nis"), "{###########}"), "</nisTrab>"
                MXml "                        <matricula>", TblConsEvento("Chapa"), "</matricula>"
                MXml "                    </ideVinculo>"
                MXml "                    <infoAvPrevio>"
                MXml "                      <detAvPrevio>"
                MXml "                        <dtAvPrv>", Format(TblConsEvento("RescisaoAviso"), "YYYY-MM-DD"), "</dtAvPrv>"
                MXml "                        <dtPrevDeslig>", Format(TblConsEvento("Rescisao"), "YYYY-MM-DD"), "</dtPrevDeslig>"
                MXml "                        <tpAvPrevio>", TblConsEvento("AvisoTipo"), "</tpAvPrevio>"
                MXml "                      </detAvPrevio>"
                MXml "                    </infoAvPrevio>"
                MXml "                  </evtAvPrevio>"
                MXml "                </eSocial>"
                MXml "              </evento>"
                '****************************************************************************************************************
                SequenciaFinal = PFormat(SequenciaFinal + 1, "#####")
                '****************************************************************************************************************
                QtdLote = QtdLote + 1
                '****************************************************************************************************************
                If QtdLote = 50 Then
                    '************************************************************************************************************
                    MsgBox "O e-Social somente aceita" + Chr(13) + "  50 Registro por Lote..." + Chr(13) + Chr(13) + "Gere uma nova Inclusão" + Chr(13) + "para gerar demais Registros...", vbExclamation, "Atenção ! ! !"
                    '************************************************************************************************************
                    GoTo 1000
                End If
                '****************************************************************************************************************
                TblConsEvento.MoveNext
                '****************************************************************************************************************
            Wend
        End If
        If QtdLote > 0 Then
            '********************************************************************************************************************
            MsgBox "Todos Registros Gerados com Sucesso !!!", vbInformation, "Atenção ! ! !"
            '********************************************************************************************************************
        Else
            '********************************************************************************************************************
            MsgBox "Não Existem Registros a Serem Gerados !!!", vbInformation, "Atenção ! ! !"
            '********************************************************************************************************************
            Set TblConsEvento = Nothing
            '********************************************************************************************************************
            Set TblConsEmpresa = Nothing
            '********************************************************************************************************************
            Set TblConsFpgEmpresa = Nothing
            '********************************************************************************************************************
            Close
            '********************************************************************************************************************
            Kill Arq
            '********************************************************************************************************************
            Screen.MousePointer = 0
            '********************************************************************************************************************
            Exit Sub
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
1000
        '************************************************************************************************************************
        Set TblConsEvento = Nothing
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    
    
    '****************************************************************************************************************************
    MXml "    </eventos>"
    MXml "  </envioLoteEventos>"
    MXml "</eSocial>    "
    '****************************************************************************************************************************
    MXmlClose
    '****************************************************************************************************************************
    Set TblConsEvento = Nothing
    '****************************************************************************************************************************
    Set TblConsEmpresa = Nothing
    '****************************************************************************************************************************
    Set TblConsFpgEmpresa = Nothing
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
       
    
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Set Chamada = CreateObject("Wscript.Shell")
    ShellArquivo = "Notepad " + Arq
    Chamada.Run ShellArquivo, vbMaximizedFocus, 1
    Set Chamada = Nothing
    '****************************************************************************************************************************
    CmdImportar.Enabled = False
    CmdBrowser.Enabled = True
    '****************************************************************************************************************************
    CmdBrowser.SetFocus
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Resultado()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblTitLista = ""
    LblTitLista = LblTitLista + MCenterSt("ID", 12) + " "
    LblTitLista = LblTitLista + "EE" + " "
    LblTitLista = LblTitLista + MCenterSt("TIP", 3) + " "
    LblTitLista = LblTitLista + MCenterSt("AMB", 3) + " "
    LblTitLista = LblTitLista + MCenterSt("SEQ", 5) + " "
    LblTitLista = LblTitLista + MCenterSt("PROTOCOLO", 26) + " "
    LblTitLista = LblTitLista + MCenterSt("DATA-HORA", 18) + " "
    LblTitLista = LblTitLista + MCenterSt("PERIODO", 12) + " "
    LblTitLista = LblTitLista + MLeftSt("USUARIO", 10) + " "
    '****************************************************************************************************************************
    FraLista.Visible = True
    '****************************************************************************************************************************
    Lista.Clear
    '****************************************************************************************************************************
    SQL = " SELECT * FROM FpgESocial" + Chr(13)
    SQL = SQL + "  WHERE Tipo IN ('R')" + Chr(13)
    SQL = SQL + "  AND   Ambiente = " + MSqlStr(Ambiente) + Chr(13)
    SQL = SQL + "  AND   Registro = " + MSqlStr("S1250") + Chr(13)
    SQL = SQL + "  AND   Empresa " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA", True, True) + Chr(13)
    SQL = SQL + "  ORDER BY Data,Hora"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + MLeftSt(TblCons("Id"), 12) + " "
            Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
            Ms = Ms + MCenterSt(TblCons("Tipo"), 3) + " "
            Ms = Ms + MCenterSt(TblCons("Ambiente"), 3) + " "
            Ms = Ms + MCenterSt(TblCons("Sequencia"), 5) + " "
            Ms = Ms + MLeftSt(TblCons("Protocoloenvio"), 26) + " "
            Ms = Ms + Format(TblCons("Data"), "DD/MM/YY") + "-" + TblCons("Hora") + " "
            Ms = Ms + Format(TblCons("DataInicio"), "DDMMYY") + "-" + Format(TblCons("DataTermino"), "DDMMYY") + " "
            Ms = Ms + MLeftSt(TblCons("Usuario"), 10)
            Lista.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Lista.SetFocus
End Sub
'********************************************************************************************************************************
Private Sub Gerados()
    '****************************************************************************************************************************
    Dim Caminho                                                                As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblTitLista = ""
    LblTitLista = LblTitLista + MCenterSt("DATA", 10) + " "
    LblTitLista = LblTitLista + MCenterSt("HORA", 8) + " "
    LblTitLista = LblTitLista + MLeftSt("ARQUIVO", 10) + " "
    '****************************************************************************************************************************
    FraLista.Visible = True
    '****************************************************************************************************************************
    Lista.Clear
    '****************************************************************************************************************************
    Caminho = MMsn("F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa"), 1)
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    Dim Spath As String
    Dim Sfile As String
    '****************************************************************************************************************************
    Spath = Caminho
    '****************************************************************************************************************************
    If Not (PathExiste(Spath)) Then GoTo 1000
    '****************************************************************************************************************************
    On Error GoTo 1000
    '****************************************************************************************************************************
    Spath = Caminho + "\"
    Sfile = Dir(Spath & "*.XML", vbDirectory)
    While Not (Sfile = "")
        If InStr(UCase(Sfile), UCase("S1250")) > 0 And InStr(UCase(Sfile), UCase(".XML")) > 0 Then
            '********************************************************************************************************************
            Arq = Caminho + "\" + Sfile
            '********************************************************************************************************************
            Ms = ""
            Ms = Ms + CStr(FileDateTime(Arq)) + " "
            Ms = Ms + Arq
            '********************************************************************************************************************
            Lista.AddItem (Ms)
            '********************************************************************************************************************
        End If
        Sfile = Dir
    Wend
    
1000
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdListar_Click()
    '****************************************************************************************************************************
    TipoDados = False
    Me.Hide
    Msg = MsgBox("Deseja Visualizar somente Dados do Retorno ???", vbInformation + vbYesNo + vbDefaultButton1, "Atenção !!! Retorno...")
    Me.Show: DoEvents
    If Msg = vbYes Then
       TipoDados = True
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblTitLista = ""
    LblTitLista = LblTitLista + MCenterSt("ID", 12) + " "
    LblTitLista = LblTitLista + "EE" + " "
    LblTitLista = LblTitLista + MCenterSt("TIP", 3) + " "
    LblTitLista = LblTitLista + MCenterSt("AMB", 3) + " "
    LblTitLista = LblTitLista + MCenterSt("SEQ", 5) + " "
    LblTitLista = LblTitLista + MCenterSt("PROTOCOLO", 26) + " "
    LblTitLista = LblTitLista + MCenterSt("DATA-HORA", 18) + " "
    LblTitLista = LblTitLista + MCenterSt("PERIODO", 12) + " "
    LblTitLista = LblTitLista + MLeftSt("USUARIO", 10) + " "
    '****************************************************************************************************************************
    FraLista.Visible = True
    '****************************************************************************************************************************
    Lista.Clear
    '****************************************************************************************************************************
    SQL = " SELECT * FROM FpgESocial" + Chr(13)
    If TipoDados = True Then
       SQL = SQL + "  WHERE Tipo IN ('X')" + Chr(13)
    Else
       SQL = SQL + "  WHERE Tipo IN ('I','R','C','X')" + Chr(13)
    End If
    SQL = SQL + "  AND   Ambiente = " + MSqlStr(Ambiente) + Chr(13)
    SQL = SQL + "  AND   Registro = " + MSqlStr("S1250") + Chr(13)
    SQL = SQL + "  AND   Empresa " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA", True, True) + Chr(13)
    SQL = SQL + "  ORDER BY Data,Hora"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = ""
            Ms = Ms + MLeftSt(TblCons("Id"), 12) + " "
            Ms = Ms + MLeftSt(TblCons("Empresa"), 2) + " "
            Ms = Ms + MCenterSt(TblCons("Tipo"), 3) + " "
            Ms = Ms + MCenterSt(TblCons("Ambiente"), 3) + " "
            Ms = Ms + MCenterSt(TblCons("Sequencia"), 5) + " "
            Ms = Ms + MLeftSt(TblCons("Protocoloenvio"), 26) + " "
            Ms = Ms + Format(TblCons("Data"), "DD/MM/YY") + "-" + TblCons("Hora") + " "
            Ms = Ms + Format(TblCons("DataInicio"), "DDMMYY") + "-" + Format(TblCons("DataTermino"), "DDMMYY") + " "
            Ms = Ms + MLeftSt(TblCons("Usuario"), 10)
            Lista.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Lista.SetFocus
End Sub
'********************************************************************************************************************************
Private Sub Lista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Lista_DblClick
        Exit Sub
    End If
    If KeyAscii = 27 Then
        KeyAscii = 0
        If OptTipo(5).Value = True Then OptTipo(0).Value = True
        FraLista.Visible = False
        Exit Sub
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdListaGerar_Click()
    If Lista.ListIndex < 0 Then
        Me.Visible = False
        MsgBox "Selecione uma Registro ...", vbInformation
        Me.Visible = True
        Exit Sub
    End If
    Lista_DblClick
End Sub
'********************************************************************************************************************************
Private Sub CmdListaSair_Click()
    If OptTipo(5).Value = True Then OptTipo(0).Value = True
    FraLista.Visible = False
    Exit Sub
End Sub
'*********************************************************************************************************************************
Private Sub Lista_DblClick()
    Dim Id                                                                     As String
    Dim Pos                                                                    As Integer
    Dim PosLoc                                                                 As Single
    Dim TamChave                                                               As Integer
    Dim TamOcorr                                                               As Integer
    Dim TamMax                                                                 As Integer
    Dim Xml                                                                    As String
    '****************************************************************************************************************************
    If OptTipo(4).Value = True And TipoDados = True Then
        '************************************************************************************************************************
        Id = Left(Lista.List(Lista.ListIndex), 12)
        '************************************************************************************************************************
        SQL = " SELECT * FROM FpgESocialDados" + Chr(13)
        SQL = SQL + " WHERE Id = " + MSqlStr(Id) + Chr(13)
        SQL = SQL + " ORDER BY Dados,Ocorrencia"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            '********************************************************************************************************************
            SQL = " SELECT MAX(LENGTH(NVL(Dados,'CHAVE'))),MAX(LENGTH(NVL(Ocorrencia,'OCORRÊNCIAS')))" + Chr(13)
            SQL = SQL + " FROM FpgESocialDados" + Chr(13)
            SQL = SQL + " WHERE Id = " + MSqlStr(Id) + Chr(13)
            Set TblConsMax = AbreTabela.SqlSELECT(SQL)
            TamChave = TblConsMax(0)
            If TamChave < 5 Then TamChave = 5
            TamOcorr = TblConsMax(1)
            Titulo = "OCORRÊNCIAS DO " + UCase(Me.Caption) + "  ID:" + Id + "  DATA:" + Format(Date, "DD/MM/YYYY") + "-" + CStr(Time)
            If Len(Titulo) > TamChave + TamOcorr + 1 Then
               TamMax = Len(Titulo)
            Else
               TamMax = TamChave + TamOcorr + 1
            End If
            Set TblConsMax = Nothing
            '********************************************************************************************************************
            Arq = PastaLinner + "Dados" + Id + ".Txt"
            '********************************************************************************************************************
            Open Arq For Output As #1
            '********************************************************************************************************************
            Print #1, String(TamMax, "#")
            Print #1, MCenterSt(Titulo, TamMax)
            Print #1, String(TamMax, "#")
            Print #1, MLeftSt("CHAVE", TamChave + 1) + "OCORRÊNCIAS"
            Print #1, String(TamMax, "-")
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Print #1, MLeftSt(MNull(TblCons("Dados")), TamChave + 1);
                Print #1, MNull(TblCons("Ocorrencia"))
                TblCons.MoveNext
            Wend
            Print #1, String(TamMax, "#")
            Close #1
            '********************************************************************************************************************
            Dim Chamada
            Set Chamada = CreateObject("Wscript.Shell")
            Chamada.Run "NOTEPAD " + Arq, 1, 1
            '********************************************************************************************************************
        End If
        Exit Sub
    End If
    '****************************************************************************************************************************
    If OptTipo(3).Value = True Then
        GerarResultado
        FraLista.Visible = False
        Exit Sub
    End If
    '****************************************************************************************************************************
    If OptTipo(5).Value = True Then
        Kill Mid(Lista.List(Lista.ListIndex), 21)
        Lista.RemoveItem (Lista.ListIndex)
        If Lista.ListCount = 0 Then
            CmdBrowser.Enabled = False
            CmdImportar.Enabled = True
        End If
        OptTipo(0).Value = True
        If Lista.ListCount = 0 Then FraLista.Visible = False
        Exit Sub
    End If
    '****************************************************************************************************************************
    Id = Left(Lista.List(Lista.ListIndex), 12)
    '****************************************************************************************************************************
    Xml = Ler_Xml(Id, "Envio")
    '****************************************************************************************************************************
    Arq = PastaLinner + "S1250_" + Id + ".Xml"
    Open Arq For Output As #1
    Print #1, Xml
    Close #1
    '****************************************************************************************************************************
    If OptTipo(3).Value = True Then
        Pos = 0
        PosLoc = 1
        For A = 1 To 10
            If InStr(PosLoc, Xml, "<descResposta>") <> 0 Then
                PosLoc = InStr(PosLoc, Xml, "<descResposta>") + 1
                Pos = Pos + 1
            Else
                Exit For
            End If
        Next A
        Ret = ""
        RetBusca = MOcor_Entre(Xml, "<descResposta>", "</descResposta>", Pos)
        If RetBusca <> "" Then Ret = Ret + RetBusca
        RetProtocolo = MOcor_Entre(Xml, "<protocoloEnvio>", "</protocoloEnvio>")
        If RetProtocolo <> "" Then Ret = Ret + Chr(13) + Chr(13) + RetProtocolo
        '************************************************************************************************************************
        Close #1
        If Ret <> "" Then
            Me.Hide
            Msg = MsgBox(Ret + Chr(13) + Chr(13) + "Deseja visualizar o Xml ???", vbInformation + vbYesNo + vbDefaultButton2, "Atenção !!! Retorno...")
            Me.Show: DoEvents
            If Msg = vbNo Then
                Exit Sub
            End If
        End If
        '************************************************************************************************************************
        Open PastaLinner + "Xml.Bat" For Output As #1
        Print #1, "@Echo off"
        Print #1, "Cls"
        '************************************************************************************************************************
        Print #1, Arq
        Print #1, "Exit"
        '************************************************************************************************************************
        Close #1
        RetVal = Shell(PastaLinner + "Xml.Bat", vbMinimizedFocus)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OptTipo(4).Value = True Then
        '************************************************************************************************************************
        Open PastaLinner + "Xml.Bat" For Output As #1
        Print #1, "@Echo off"
        Print #1, "Cls"
        '************************************************************************************************************************
        Print #1, Arq
        Print #1, "Exit"
        '************************************************************************************************************************
        Close #1
        RetVal = Shell(PastaLinner + "Xml.Bat", vbMinimizedFocus)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If OptTipo(5).Value = True Then OptTipo(0).Value = True
    FraLista.Visible = False
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub GerarResultado()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdImportar.Enabled = False
    '****************************************************************************************************************************
    Dim Id                                                                     As String
    Dim ProtocoloEnvio                                                         As String
    Dim WW                                                                     As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Id = Left(Lista.List(Lista.ListIndex), 12)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM FpgESocial" + Chr(13)
    SQL = SQL + "  WHERE Id = " + MSqlStr(Id) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Sequencia = TblCons("Sequencia")
        ProtocoloEnvio = TblCons("ProtocoloEnvio")
        '************************************************************************************************************************
        Arq = MMsn("F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa") + "\S1250_" + Sequencia + "-esocial-consloteevt.xml", 1)
        '************************************************************************************************************************
        MXmlOpen Arq
        '************************************************************************************************************************
        MXml "<?xml version=" + MChrStr("1.0") + " encoding=" + MChrStr("utf-8") + "?" + ">"
        MXml "<eSocial xmlns=" + MChrStr("http://www.esocial.gov.br/schema/lote/eventos/envio/consulta/retornoProcessamento/v1_0_0") + ">"
        MXml "    <consultaLoteEventos>"
        MXml "       <protocoloEnvio>", ProtocoloEnvio, "</protocoloEnvio>"
        MXml "    </consultaLoteEventos>"
        MXml " </eSocial>"
        '************************************************************************************************************************
        MXmlClose
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        Set Chamada = CreateObject("Wscript.Shell")
        ShellArquivo = "Notepad " + Arq
        Chamada.Run ShellArquivo, vbMaximizedFocus, 1
        Set Chamada = Nothing
        '************************************************************************************************************************
        CmdImportar.Enabled = False
        CmdBrowser.Enabled = True
        '************************************************************************************************************************
        CmdBrowser.SetFocus
        '************************************************************************************************************************
        Close
        '************************************************************************************************************************
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdBrowser_Click()
    '****************************************************************************************************************************
    Dim Xml                                                                    As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    CmdBrowser.Enabled = False
    '****************************************************************************************************************************
    If OptTipo(0).Value = True Then Arq = MMsn("F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa") + "\S1250_" + Sequencia + ".XML", 1)
    If OptTipo(3).Value = True Then Arq = MMsn("F:\Integrado\" + CaminhoOracle + "\Folha\ESocial\Empresa" + TblWorkEmp("Empresa") + "\S1250_" + Sequencia + "-esocial-consloteevt.xml", 1)
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "S1250_" + Sequencia + ".Xml"
    '****************************************************************************************************************************
    Open Arq For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close #99
    Close #100
    '****************************************************************************************************************************
    Open ArqTmpXml For Input As #99
    Line Input #99, Xml
    Close
    '****************************************************************************************************************************
    Id = PSqlRegTimer(12)
    '****************************************************************************************************************************
    SQL = " INSERT INTO FpgESocial(" + Chr(13)
    SQL = SQL + " Id," + Chr(13)
    SQL = SQL + " Tipo," + Chr(13)
    SQL = SQL + " Ambiente," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Sequencia," + Chr(13)
    SQL = SQL + " SequenciaFinal," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " Hora," + Chr(13)
    SQL = SQL + " ProtocoloEnvio," + Chr(13)
    SQL = SQL + " DataInicio," + Chr(13)
    SQL = SQL + " DataTermino," + Chr(13)
    SQL = SQL + " Usuario," + Chr(13)
    SQL = SQL + " Arquivo)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Id) + "," + Chr(13)                                                                                                              'Id
    SQL = SQL + MSqlStr(Tipo) + "," + Chr(13)                                                                                                            'Tipo
    SQL = SQL + MSqlStr(Ambiente) + "," + Chr(13)                                                                                                        'Ambiente
    SQL = SQL + MSqlStr("S1250") + "," + Chr(13)                                                                                                         'Registro
    SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)                                                                                                       'Sequencia
    SQL = SQL + MSqlStr(SequenciaFinal) + "," + Chr(13)                                                                                                  'SequenciaFinal
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                                           'Empresa
    SQL = SQL + MsqlDat(Date) + "," + Chr(13)                                                                                                            'Data
    SQL = SQL + MSqlStr(CStr(Time)) + "," + Chr(13)                                                                                                      'Hora
    SQL = SQL + MSqlStr("") + "," + Chr(13)                                                                                                              'Protocoloenvio
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                              'Datainicio
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                              'Datatermino
    SQL = SQL + MSqlStr(Usuariooracle) + "," + Chr(13)                                                                                                   'Usuario
    SQL = SQL + MSqlStr(UCase(TxtArquivo + "\S1250_" + Sequencia + "-esocial-evt.Xml")) + ")"                                                            'Arquivo
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Gravar_Xml Id, "Envio", Xml
    '****************************************************************************************************************************
    If OptTipo(0).Value = True Then FileCopy ArqTmpXml, TxtArquivo + "\S1250_" + Sequencia + "-esocial-evt.Xml"
    If OptTipo(3).Value = True Then FileCopy ArqTmpXml, TxtArquivo + "\S1250_" + Sequencia + "-esocial-consloteevt.xml"
    '****************************************************************************************************************************
    Me.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    If ArquivExiste(Arq) Then Kill Arq
    '****************************************************************************************************************************
    Me.Visible = True
    '****************************************************************************************************************************
    CarregaRetorno
    '****************************************************************************************************************************
    OptTipo(4).Value = True
    '****************************************************************************************************************************
    If OptTipo(3).Value = True Then
       CarregaFpgEsocialDados
    End If
    '****************************************************************************************************************************
    CmdImportar.Enabled = True
    '****************************************************************************************************************************
    SQL = " DELETE FpgESocial_Xml" + Chr(13)
    SQL = SQL + " WHERE Id IN (" + Chr(13)
    SQL = SQL + "               SELECT Id" + Chr(13)
    SQL = SQL + "               FROM FpgESocial" + Chr(13)
    SQL = SQL + "               WHERE Registro = 'S1250'" + Chr(13)
    SQL = SQL + "               AND   ProtocoloEnvio IS NULL" + Chr(13)
    SQL = SQL + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    
    SQL = " DELETE FpgESocialDados" + Chr(13)
    SQL = SQL + " WHERE Id IN (" + Chr(13)
    SQL = SQL + "               SELECT Id" + Chr(13)
    SQL = SQL + "               FROM FpgESocial" + Chr(13)
    SQL = SQL + "               WHERE Registro = 'S1250'" + Chr(13)
    SQL = SQL + "               AND   ProtocoloEnvio IS NULL" + Chr(13)
    SQL = SQL + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE FpgESocial" + Chr(13)
    SQL = SQL + " WHERE Id IN (" + Chr(13)
    SQL = SQL + "               SELECT Id" + Chr(13)
    SQL = SQL + "               FROM FpgESocial" + Chr(13)
    SQL = SQL + "               WHERE Registro = 'S1250'" + Chr(13)
    SQL = SQL + "               AND   ProtocoloEnvio IS NULL" + Chr(13)
    SQL = SQL + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CarregaRetorno()
    '****************************************************************************************************************************
    Dim ArqEnvio                                                               As String
    Dim ArqErro                                                                As String
    Dim ArqRetorno                                                             As String
    Dim Id                                                                     As String
    Dim ProtocoloEnvio                                                         As String
    Dim Tentativa                                                              As Integer
    Dim WW                                                                     As String
    Dim Xml                                                                    As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error GoTo 0
    '****************************************************************************************************************************
    ArqEnvio = UCase(TxtArquivo + "\S1250_" + Sequencia)
    If OptTipo(0).Value = True Then ArqRetorno = Replace(ArqEnvio, "REMESSA", "RETORNO") + "-RET-ESOCIAL-LOTEEVT.XML"
    If OptTipo(3).Value = True Then ArqRetorno = Replace(ArqEnvio, "REMESSA", "RETORNO") + "-RET-ESOCIAL-CONSLOTEEVT.XML"
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    ArqErro = Replace(ArqRetorno, ".XML", ".ERR")
    '****************************************************************************************************************************
    For Tentativa = 1 To 10
        Sleep (1000)
        If ArquivExiste(ArqErro) = True Then Exit For
        If ArquivExiste(ArqRetorno) Then GoTo 1000
        Sleep (5000)
    Next Tentativa
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Ms = ""
    Ms = Ms + "NÃO EXISTE O ARQUIVO:" + Chr(13)
    Ms = Ms + "S1250" + MRight(ArqRetorno, "\S1250") + Chr(13) + Chr(13)
    Ms = Ms + "NÃO PASTA:" + Chr(13)
    Ms = Ms + MLeft(ArqRetorno, "\S1250")
    Ms = MMsn(Ms, 1)
    MsgBox Ms, vbCritical, "Atenção!"
    '****************************************************************************************************************************
    ArqErro = Replace(ArqRetorno, ".XML", ".ERR")
    If ArquivExiste(ArqErro) = True Then
        '************************************************************************************************************************
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run "NotePad " + ArqErro, 1, 0
        Set Chamada = Nothing
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    Exit Sub
    '****************************************************************************************************************************
1000
    '****************************************************************************************************************************
    SQL = "SELECT Id" + Chr(13)
    SQL = SQL + " FROM FpgESocial" + Chr(13)
    If OptTipo(0).Value = True Then SQL = SQL + " WHERE Tipo = 'I'" + Chr(13)
    If OptTipo(3).Value = True Then SQL = SQL + " WHERE Tipo = 'C'" + Chr(13)
    SQL = SQL + " AND   Ambiente = '1'" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Sequencia = " + MSqlStr(Sequencia) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr("S1250") + Chr(13)
    Set TblConsId = AbreTabela.SqlSELECT(SQL)
    Id = TblConsId("Id")
    Set TblConsId = Nothing
    '****************************************************************************************************************************
    ArqTmpXml = PastaLinner + "\S1250.Xml"
    '****************************************************************************************************************************
    Close
    Open ArqRetorno For Input As #99
    Open ArqTmpXml For Output As #100
    While Not EOF(99)
        Line Input #99, WW
        Print #100, Trim(WW);
    Wend
    Print #100,
    Close
    '****************************************************************************************************************************
    Open ArqTmpXml For Input As #100
    Line Input #100, Xml
    '****************************************************************************************************************************
    ProtocoloEnvio = MOcor_Entre(Xml, "<protocoloEnvio>", "</protocoloEnvio>")
    '****************************************************************************************************************************
    If OptTipo(0).Value = True Or OptTipo(3).Value = True Then
        Descricao = MOcor_Entre(Xml, "<descricao>", "</descricao>") + Chr(13) + MOcor_Entre(Xml, "<descResposta>", "</descResposta>")
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
        MsgBox Utf8ToAsc(Descricao), vbInformation, "Atenção!"
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = " UPDATE FpgESocial SET " + Chr(13)
    SQL = SQL + " ProtocoloEnvio = " + MSqlStr(ProtocoloEnvio) + Chr(13)
    SQL = SQL + " WHERE Id = " + MSqlStr(Id)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Gravar_Xml Id, "Retorno", Xml
    '****************************************************************************************************************************
    Id = PSqlRegTimer(12)
    '****************************************************************************************************************************
    SQL = " INSERT INTO FpgESocial(" + Chr(13)
    SQL = SQL + " Id," + Chr(13)
    SQL = SQL + " Tipo," + Chr(13)
    SQL = SQL + " Ambiente," + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Sequencia," + Chr(13)
    SQL = SQL + " SequenciaFinal," + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " Hora," + Chr(13)
    SQL = SQL + " ProtocoloEnvio," + Chr(13)
    SQL = SQL + " DataInicio," + Chr(13)
    SQL = SQL + " DataTermino," + Chr(13)
    SQL = SQL + " Usuario," + Chr(13)
    SQL = SQL + " Arquivo)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + MSqlStr(Id) + "," + Chr(13)                                                                                                            'Id
    If OptTipo(0).Value = True Then SQL = SQL + MSqlStr("R") + "," + Chr(13)                                                                           'Tipo
    If OptTipo(3).Value = True Then SQL = SQL + MSqlStr("X") + "," + Chr(13)                                                                           'Tipo
    SQL = SQL + MSqlStr(Ambiente) + "," + Chr(13)                                                                                                      'Ambiente
    SQL = SQL + MSqlStr("S1250") + "," + Chr(13)                                                                                                       'Registro
    SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)                                                                                                     'Sequencia
    SQL = SQL + MSqlStr(SequenciaFinal) + "," + Chr(13)                                                                                                'SequenciaFinal
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                                                                         'Empresa
    SQL = SQL + MsqlDat(Date) + "," + Chr(13)                                                                                                          'Data
    SQL = SQL + MSqlStr(CStr(Time)) + "," + Chr(13)                                                                                                    'Hora
    SQL = SQL + MSqlStr(ProtocoloEnvio) + "," + Chr(13)                                                                                                'Protocoloenvio
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                            'Datainicio
    SQL = SQL + MsqlDat(TblWorkEmp("Data")) + "," + Chr(13)                                                                                            'Datatermino
    SQL = SQL + MSqlStr(Usuariooracle) + "," + Chr(13)                                                                                                 'Usuario
    SQL = SQL + MSqlStr(ArqRetorno) + ")" + Chr(13)                                                                                                    'Arquivo
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Gravar_Xml Id, "Envio", Xml
    '****************************************************************************************************************************
    Gravar_Xml Id, "Retorno", Xml
    '****************************************************************************************************************************
    If ArquivExiste(ArqRetorno) Then Kill ArqRetorno
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CarregaFpgEsocialDados()
    Dim ALoop                                                                  As Double
    Dim Chave                                                                  As String
    Dim Dados                                                                  As String
    Dim DadosOk                                                                As Boolean
    Dim Descricao                                                              As String
    Dim Id                                                                     As String
    Dim IdInclusao                                                             As String
    Dim Inclusao(99)                                                           As String
    Dim InclusaoEvt                                                            As String
    Dim InclusaoId(99)                                                         As String
    Dim Item                                                                   As Integer
    Dim Ocorrencia                                                             As String
    Dim PosicaoXml                                                             As Double
    Dim Recibo                                                                 As String
    Dim Resposta                                                               As String
    Dim RespostaEvt                                                            As String
    Dim RespostaOk                                                             As String
    Dim Sequencia                                                              As String
    Dim Xml                                                                    As String
    Dim XmlInclusao                                                            As String
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    FraPrincipal.Enabled = False
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    SQL = " SELECT Id" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT Id FROM FpgESocial" + Chr(13)
    SQL = SQL + "       WHERE Registro  = " + MSqlStr("S1250") + Chr(13)
    SQL = SQL + "       AND   Tipo = 'X'" + Chr(13)
  '  SQL = SQL + "       AND   Empresa " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA", True, True) + Chr(13)
    SQL = SQL + "       MINUS" + Chr(13)
    SQL = SQL + "       SELECT Id FROM FpgESocialDados" + Chr(13)
    SQL = SQL + "       WHERE Ocorrencia IS NOT NULL" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + " ORDER BY Id" + Chr(13)
    Set TblConsId = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsId.EOF) Then
        TblConsId.MoveFirst
        While Not (TblConsId.EOF)
            '********************************************************************************************************************
            Arquivo.BeginTrans
            '********************************************************************************************************************
            Id = TblConsId("Id")
            '********************************************************************************************************************
            Me.Caption = "Analisando XML " + Id + " ...": DoEvents
            '********************************************************************************************************************
         '   Xml = Ler_Xml(Id, "Envio")
            '********************************************************************************************************************
            SQL = " SELECT Sequencia FROM FpgESocial" + Chr(13)
            SQL = SQL + " WHERE Registro  = " + MSqlStr("S1250") + Chr(13)
            SQL = SQL + " AND   Id = " + MSqlStr(Id)
            Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
            Sequencia = TblConsSeq("Sequencia")
            Set TblConsSeq = Nothing
            '********************************************************************************************************************
            SQL = " SELECT Id FROM FpgESocial" + Chr(13)
            SQL = SQL + " WHERE Registro  = " + MSqlStr("S1250") + Chr(13)
            SQL = SQL + " AND   Tipo = 'I'" + Chr(13)
            SQL = SQL + " AND   Sequencia = " + MSqlStr(Sequencia) + Chr(13)
            SQL = SQL + " ORDER BY Id DESC"
            Set TblConsSeq = AbreTabela.SqlSELECT(SQL)
            IdInclusao = TblConsSeq("Id")
            Set TblConsSeq = Nothing
            '********************************************************************************************************************
           ' XmlInclusao = Ler_Xml(IdInclusao, "Envio")
            '********************************************************************************************************************
            Item = 0
            '********************************************************************************************************************
            PosicaoXml = 0
            '********************************************************************************************************************
            For ALoop = 1 To 99999
                '****************************************************************************************************************
               ' InclusaoEvt = Localizar_Xml(XmlInclusao, "<evento Id=", , , PosicaoXml)
                '****************************************************************************************************************
                If Localizar_XmlPos > PosicaoXml Then PosicaoXml = Localizar_XmlPos
                '****************************************************************************************************************
              '  Chave = Localizar_Xml(XmlInclusao, "<cpfTrab>", "<ideVinculo>", , PosicaoXml)
                '****************************************************************************************************************
                If Chave = "" Then Exit For
                '****************************************************************************************************************
                If Localizar_XmlPos > PosicaoXml Then PosicaoXml = Localizar_XmlPos
                '****************************************************************************************************************
                Item = Item + 1
                Inclusao(Item) = Chave
                InclusaoId(Item) = InclusaoEvt
                '****************************************************************************************************************
            Next ALoop
            '********************************************************************************************************************
            PosicaoXml = 0
            '********************************************************************************************************************
            DadosOk = False
            '********************************************************************************************************************
            RespostaOk = "Lote não processado."
            '********************************************************************************************************************
           ' If Localizar_Xml(Xml, "<descResposta>", "<status>") = "Lote processado com sucesso." Then
                '****************************************************************************************************************
                If Localizar_XmlPos > PosicaoXml Then PosicaoXml = Localizar_XmlPos
                '****************************************************************************************************************
                Item = 0
                '****************************************************************************************************************
                For ALoop = 1 To 99999
                    '************************************************************************************************************
                    Item = Item + 1
                    Chave = Inclusao(Item)
                    InclusaoEvt = InclusaoId(Item)
                    '************************************************************************************************************
                    Ocorrencia = ""
                    '************************************************************************************************************
                 '   RespostaEvt = Localizar_Xml(Xml, "<retornoEvento Id=" + Chr(34) + InclusaoEvt, , , PosicaoXml)
                    '************************************************************************************************************
                    If Localizar_XmlPos > PosicaoXml Then PosicaoXml = Localizar_XmlPos
                    '************************************************************************************************************
                  '  Resposta = Localizar_Xml(Xml, "<descResposta>", "<processamento>", , PosicaoXml)
                    '************************************************************************************************************
                    If Localizar_XmlPos > PosicaoXml Then PosicaoXml = Localizar_XmlPos
                    '************************************************************************************************************
                    If Resposta <> "" Then
                        If Resposta = "Sucesso." Then
                           RespostaOk = Resposta
                        Else
                            RespostaOk = "Lote não processado."
                            '****************************************************************************************************
                          '  Ocorrencia = Localizar_Xml(Xml, "<descricao>", "<ocorrencias>", "<retornoEvento>", PosicaoXml)
                            '****************************************************************************************************
                            If Localizar_XmlPos > PosicaoXml Then PosicaoXml = Localizar_XmlPos
                            '****************************************************************************************************
                            RespostaOk = RespostaOk + Resposta + Ocorrencia
                        End If
                        '********************************************************************************************************
                        If Chave <> "" Then
                            '***************************************************************************************************
                            SQL = " SELECT Chapa,Nome" + Chr(13)
                            SQL = SQL + " FROM FpgCadFuncionario" + Chr(13)
                           ' SQL = SQL + " WHERE Empresa " + Vinculo_EmpresaCabeca(TblWorkEmp("Empresa"), "FOLHA", True, True) + Chr(13)
                            SQL = SQL + " AND   Cpf = " + MSqlStr(PFormat(Chave, "{###.###.###-##}")) + Chr(13)
                            Set TblConsEvento = AbreTabela.SqlSELECT(SQL)
                            If Not (TblConsEvento.EOF) Then
                                '************************************************************************************************
                                Dados = TblConsEvento("Chapa")
                                Descricao = TblConsEvento("Nome")
                                '************************************************************************************************
                                Me.Caption = "Analisando XML " + Id + " ...  " + Dados + " " + Descricao: DoEvents
                                '************************************************************************************************
                                SQL = " SELECT Id FROM FpgESocialDados" + Chr(13)
                                SQL = SQL + " WHERE Id = " + MSqlStr(Id) + Chr(13)
                                SQL = SQL + " AND   Dados = " + MSqlStr(Dados) + Chr(13)
                                Set TblConsDados = AbreTabela.SqlSELECT(SQL)
                                If TblConsDados.EOF Then
                                   '********************************************************************************************
                                   If Ocorrencia <> "" _
                                      And InStr(Ocorrencia, "Ja existe no sistema registro com mesmo codigo de identificacao") = 0 _
                                      And InStr(Ocorrencia, "Foi localizado no sistema um evento em duplicidade") = 0 Then
                                       Dados = ""
                                   End If
                                   '********************************************************************************************
                                    SQL = "INSERT INTO FpgESocialDados(Id,Dados,Ocorrencia)" + Chr(13)
                                    SQL = SQL + " VALUES(" + Chr(13)
                                    SQL = SQL + MSqlStr(Id) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(Dados) + "," + Chr(13)
                                    SQL = SQL + MSqlStr(Left("|S1250|" + Chave + "-" + Descricao + "|" + RespostaOk + "|", 2048)) + ")" + Chr(13)
                                    AbreTabela.SqlSELECT (SQL)
                                    '********************************************************************************************
                                    DadosOk = True
                                    '********************************************************************************************
                                End If
                                '************************************************************************************************
                                Set TblConsDados = Nothing
                                '************************************************************************************************
                            End If
                            '****************************************************************************************************
                            Set TblConsEvento = Nothing
                            '****************************************************************************************************
                        Else
                            Exit For
                        End If
                        '********************************************************************************************************
                    Else
                        Exit For
                    End If
                    '************************************************************************************************************
                Next ALoop
                '****************************************************************************************************************
           ' End If
            '********************************************************************************************************************
            If DadosOk = False Then
                '****************************************************************************************************************
                SQL = "INSERT INTO FpgESocialDados(Id,Dados,Ocorrencia)" + Chr(13)
                SQL = SQL + " VALUES(" + Chr(13)
                SQL = SQL + MSqlStr(Id) + "," + Chr(13)
                SQL = SQL + MSqlStr("") + "," + Chr(13)
                SQL = SQL + MSqlStr(Left("|S1250|NÃO PROCESSADO|" + RespostaOk + "|", 2048)) + ")" + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            Arquivo.CommitTrans
            '********************************************************************************************************************
            TblConsId.MoveNext
        Wend
    End If
    Set TblConsId = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    FraPrincipal.Enabled = True
    '****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub CmdSair_Click()
    Unload Me
End Sub
