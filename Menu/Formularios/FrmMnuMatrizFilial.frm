VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmMnuSincBanco 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sicronização do Banco de Dados da  Filial"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   390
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
   Icon            =   "FrmMnuMatrizFilial.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Crystal.CrystalReport Imprimir 
      Left            =   120
      Top             =   5790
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
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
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
      Begin VB.Frame FraArq 
         Height          =   1245
         Left            =   720
         TabIndex        =   13
         Top             =   4050
         Width           =   10005
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   210
            Top             =   900
            Width           =   9615
            _ExtentX        =   16960
            _ExtentY        =   450
            BackColor       =   16448241
            ForeColor       =   16776960
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FillColor       =   6423061
            Picture         =   "FrmMnuMatrizFilial.frx":08CA
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   2
         End
         Begin VB.ListBox ListaArq 
            BackColor       =   &H00FAFAF1&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00620215&
            Height          =   720
            Left            =   210
            TabIndex        =   14
            Top             =   140
            Width           =   9615
         End
      End
      Begin VB.Frame Frame1 
         Height          =   2025
         Left            =   750
         TabIndex        =   4
         Top             =   2910
         Width           =   10005
         Begin VB.ListBox Lista 
            BackColor       =   &H00FAFAF1&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00620215&
            Height          =   1815
            Left            =   210
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   12
            Top             =   120
            Width           =   9615
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   6570
         Picture         =   "FrmMnuMatrizFilial.frx":08E6
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5150
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   1000
         Left            =   780
         Picture         =   "FrmMnuMatrizFilial.frx":11B0
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5150
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   2655
         Left            =   90
         TabIndex        =   1
         Top             =   240
         Width           =   11145
         _Version        =   65536
         _ExtentX        =   19659
         _ExtentY        =   4683
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtDtMin 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5850
            MaxLength       =   10
            TabIndex        =   8
            Top             =   1785
            Width           =   1500
         End
         Begin VB.TextBox TxtDtMax 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7860
            MaxLength       =   10
            TabIndex        =   9
            Top             =   1785
            Width           =   1500
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   1965
            Left            =   9630
            Picture         =   "FrmMnuMatrizFilial.frx":1A7A
            Stretch         =   -1  'True
            Top             =   150
            Width           =   1425
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            Caption         =   "à"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00620215&
            Height          =   330
            Left            =   7335
            TabIndex        =   11
            Top             =   1785
            Width           =   540
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Selecione o Período do Movimento a Gerar Pedido de Transmissão : "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00620215&
            Height          =   225
            Left            =   60
            TabIndex        =   10
            Top             =   1785
            Width           =   5790
         End
         Begin VB.Label LblServico 
            Alignment       =   2  'Center
            BackColor       =   &H00DC8A13&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " MATRIZ            FILIAL"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   21.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   585
            Left            =   60
            TabIndex        =   7
            Top             =   1080
            Width           =   9405
         End
         Begin VB.Label LblArquivo 
            Alignment       =   2  'Center
            BackColor       =   &H00FAFAF1&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   300
            Left            =   60
            TabIndex        =   6
            Top             =   2190
            Width           =   11025
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00985A4C&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "ESTE MÓDULO SINCRONIZA O BANCO DE DADOS DESTA FILIAL COM BASE NO BANCO DA MATRIZ"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   1050
            Left            =   60
            TabIndex        =   5
            Top             =   150
            Width           =   9400
         End
      End
   End
End
Attribute VB_Name = "FrmMnuSincBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DatMaxSql As String
Dim DatMinSql As String
Dim Empresa As String
Dim SincCaminho As String
Dim SincCampoData As String
Dim SincChave As String
Dim SincColuna(200) As String
Dim SincCondicao As String
Dim SincCpo(99) As String
Dim SincDirecao As String
Dim SincFilial As String
Dim SincQtd As Integer
Dim SincSubEscrever As String
Dim SincTabela As String
Dim SincTipo(200) As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Empresa = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    LblServico = "@" + ServicoMatriz + "   " + "@" + ServicoLoja
    If ServicoMatriz = ServicoLoja Then
        Me.Hide
        MsgBox "Não pode ser o mesmos Serviços ... Mude a Empresa ...", vbCritical, "Atenção ! ! !"
        Unload Me
        Exit Sub
    End If
    Me.Show
    TxtDtMin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    TxtDtMax = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    ConectarMatriz
    '****************************************************************************************************************************
    SQL = "SELECT * FROM MnuSincTabela@" + ServicoMatriz + "  " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Lista.Clear
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        Lista.AddItem (Left(TblCons("Nome") + Space(45), 45) + " " + Left(TblCons("Tabela") + Space(25), 25) + "  " + TblCons("Registro"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    FraArq.Left = 750
    FraArq.Top = 4980
    FraArq.Visible = False
    '************************************************************************************************************
    Termometro.Visible = False
    '************************************************************************************************************
    MDIForm1.FraCmd.Visible = False
    MDIForm1.MnuArq.Visible = False
    MDIForm1.MnuSis.Visible = False
    MDIForm1.MnuOpe.Visible = False
    MDIForm1.MnuSincronismo.Visible = False
    MDIForm1.MnuSobre.Visible = False
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOk_Click()
    ListaArq.Clear
    FraArq.Visible = True
    CmdOk.Visible = False
    CmdCancel.Visible = False
    DoEvents
    Sincronizar
    Unload Me
End Sub
Private Sub TxtDtMin_GotFocus()
    TxtDtMin.SelStart = 0
    TxtDtMin.SelLength = Len(TxtDtMin)
    TxtDtMin.BackColor = &H80000016
End Sub
Private Sub TxtDtMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDtMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDtMin_LostFocus()
    TxtDtMin.BackColor = &HFFFFFF
    If TxtDtMin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDtMin: Mascara: TxtDtMin = MascRet
    End If
End Sub
Private Sub TxtDtMax_GotFocus()
    TxtDtMax.SelStart = 0
    TxtDtMax.SelLength = Len(TxtDtMax)
    TxtDtMax.BackColor = &H80000016
End Sub
Private Sub TxtDtMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDtMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDtMax_LostFocus()
    TxtDtMax.BackColor = &HFFFFFF
    If TxtDtMax <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDtMax: Mascara: TxtDtMax = MascRet
    End If
End Sub
Private Sub Sincronizar()
    Me.Hide
    MsgSair = MsgBox("Deseja realmente ajustar os arquivos da Filial " + Empresa + " Base Matriz ?", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    If MsgSair = vbYes Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        ConectarFilial
        '************************************************************************************************************************
        SQL = "UPDATE SenhaLinner@" + ServicoLoja + " SET Senha = (SELECT Senha FROM SenhaLinner@" + ServicoMatriz + " WHERE Sequencia = 1 ) WHERE Sequencia = 1"
        AbreTabela.SqlSELECT (SQL)
        SQL = "UPDATE SenhaLinner@" + ServicoLoja + " SET Fator = (SELECT Fator FROM SenhaLinner@" + ServicoMatriz + " WHERE Sequencia = 1 ) WHERE Sequencia = 1"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        Me.Show
        DoEvents
        '************************************************************************************************************************
        MascTip = "##/##/####": MascCpo = TxtDtMin: Mascara: DatMinSql = MascRetSql
        MascTip = "##/##/####": MascCpo = TxtDtMax: Mascara: DatMaxSql = MascRetSql
        '************************************************************************************************************************
        For A = 0 To Lista.ListCount - 1
            If Lista.Selected(A) = True Then
                '****************************************************************************************************************
                Lista.ListIndex = A
                Lista.TopIndex = A
                '****************************************************************************************************************
                ConectarMatriz
                '************************************************************************************************************************
                SQL = "SELECT * FROM MnuSincTabelaSeq@" + ServicoMatriz + " WHERE Registro = " + AspTip + Right(Lista.List(A), 10) + AspTip + " ORDER BY Sequencia,Tabela"
                Set TblConsTransm = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsTransm.EOF) Then
                    '************************************************************************************************************
                    TblConsTransm.MoveFirst
                    '************************************************************************************************************
                    ListaArq.Clear
                    '************************************************************************************************************
                    While Not (TblConsTransm.EOF)
                        Ms = Left(TblConsTransm("Tabela") + Space(30), 30) + " "
                        '********************************************************************************************************
                        If TblConsTransm("Direcao") = "0" Then Ms = Ms + " Matriz <-> Filial "
                        If TblConsTransm("Direcao") = "1" Then Ms = Ms + " Matriz ->> Filial "
                        If TblConsTransm("Direcao") = "2" Then Ms = Ms + " Filial ->> Matriz "
                        '********************************************************************************************************
                        If TblConsTransm("SubEscrever") = "1" Then Ms = Ms + " Inclusão Registro    "
                        If TblConsTransm("SubEscrever") = "2" Then Ms = Ms + " Comparativo de Campos"
                        If TblConsTransm("SubEscrever") = "3" Then Ms = Ms + " Reservas de Códigos  "
                        If TblConsTransm("SubEscrever") = "4" Then Ms = Ms + " Todos os Campos      "
                        '********************************************************************************************************
                        ListaArq.AddItem (Ms)
                        '********************************************************************************************************
                        TblConsTransm.MoveNext
                    Wend
                    '************************************************************************************************************
                    TblConsTransm.MoveFirst
                    ListaArq.ListIndex = 0
                    '************************************************************************************************************
                    Dim TbSincTabela(999)
                    Dim TbSincChave(999)
                    Dim TbSincCondicao(999)
                    Dim TbSincSubEscrever(999)
                    Dim TbSincDirecao(999)
                    Dim TbSincCampoData(999)
                    '************************************************************************************************************
                    SeqW = 0
                    While Not (TblConsTransm.EOF)
                        '************************************************************************************************************
                        SeqW = SeqW + 1
                        '************************************************************************************************************
                        TbSincTabela(SeqW) = TblConsTransm("Tabela")
                        TbSincChave(SeqW) = Trim(MNull(TblConsTransm("Chave")))
                        TbSincCondicao(SeqW) = UCase(MNull(TblConsTransm("Condicao")))
                        TbSincCondicao(SeqW) = Replace(TbSincCondicao(SeqW), "##/##/#### AND ##/##/####", DatMinSql + " AND " + DatMaxSql)
                        TbSincCondicao(SeqW) = Replace(TbSincCondicao(SeqW), Chr(34), "'")
                        TbSincSubEscrever(SeqW) = MNull(TblConsTransm("SubEscrever"))
                        TbSincDirecao(SeqW) = TblConsTransm("Direcao")
                        TbSincCampoData(SeqW) = MNull(TblConsTransm("CampoData"))
                        '************************************************************************************************************
                        TblConsTransm.MoveNext
                    Wend
                    Set TblConsTransm = Nothing
                    '************************************************************************************************************
                    For ALoop = 1 To SeqW
                        SincTabela = TbSincTabela(ALoop)
                        SincChave = TbSincChave(ALoop)
                        SincCondicao = TbSincCondicao(ALoop)
                        SincSubEscrever = TbSincSubEscrever(ALoop)
                        SincDirecao = TbSincDirecao(ALoop)
                        SincCampoData = TbSincCampoData(ALoop)
                        '********************************************************************************************************
                        TestarEstrutura
                        '********************************************************************************************************
                        If SincSubEscrever = "1" Then SincronizacaoRegistro
                        If SincSubEscrever = "2" Then SincronizacaoRegistro: Sincronizacao
                        If SincSubEscrever = "3" Then SincronizacaoReserva
                        If SincSubEscrever = "4" Then SincronizacaoRegistro: SincronizacaoTodos
                        '********************************************************************************************************
                        Termometro.Visible = False
                        '********************************************************************************************************
                        If ListaArq.ListIndex < ListaArq.ListCount - 1 Then
                            ListaArq.ListIndex = ListaArq.ListIndex + 1
                            ListaArq.TopIndex = ListaArq.ListIndex
                        End If
                    Next ALoop
                End If
            End If
        Next A
       '************************************************************************************************************************
        Screen.MousePointer = 0
    End If
End Sub
Private Sub SincronizacaoRegistro()
    SincWHERE = SincCondicao
    If SincWHERE <> "" Then SincWHERE = " WHERE " + Chr(13) + Replace(SincWHERE, "##", Empresa) + Chr(13)
    If InStr(SincCampoData, ".") = 0 Then
        If SincCampoData <> "" Then
            If SincWHERE <> "" Then
                SincWHERE = SincWHERE + " AND " + Chr(13) + SincCampoData + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax)
            Else
                SincWHERE = " WHERE " + Chr(13) + SincCampoData + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax)
            End If
        End If
    Else
        If SincWHERE <> "" Then
            SincWHERE = SincWHERE + " AND (" + SincChave + ") IN (SELECT " + SincChave + " FROM " + MLeft(SincCampoData, ".") + "@" + ServicoMatriz + "  WHERE " + MRight(SincCampoData, ".") + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax) + ")"
        Else
            SincWHERE = " WHERE " + Chr(13) + "(" + SincChave + ") IN (SELECT " + SincChave + " FROM " + MLeft(SincCampoData, ".") + "@" + ServicoMatriz + "  WHERE " + MRight(SincCampoData, ".") + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax) + ")"
        End If
    End If
    If SincWHERE = "" Then
        SincWHERE = " WHERE " + Chr(13)
    End If
    '****************************************************************************************************************************
    If SincDirecao = "0" Or SincDirecao = "1" Then
        '************************************************************************************************************************
        ConectarFilial
        '************************************************************************************************************************
        LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [ANALISANDO]      DA MATRIZ PARA A FILIAL")
        DoEvents
        '************************************************************************************************************************
        SQL = "DROP TABLE TxRx.Sincronismo"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE TABLE TxRx.Sincronismo " + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " AS " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " /*+ APPEND */ " + Chr(13)
        SQL = SQL + " " + SincChave + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
        If Len(SincWHERE) > 10 Then SQL = SQL + " " + Replace(UCase(SincWHERE), UCase(SincTabela), SincTabela + "@" + ServicoMatriz)
        '************************************************************************************************************************
        SQL = SQL + " MINUS " + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " /*+ APPEND */ " + Chr(13)
        SQL = SQL + " " + SincChave + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
        If Len(SincWHERE) > 10 Then SQL = SQL + " " + Replace(UCase(SincWHERE), UCase(SincTabela), SincTabela + "@" + ServicoLoja)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [INCLUINDO]       DA MATRIZ PARA A FILIAL")
        DoEvents
        '************************************************************************************************************************
        SQL = "SELECT " + SincChave + " FROM TxRx.Sincronismo ORDER BY " + SincChave
        Termometro.Visible = True
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Termometro.Value = Termometro.Value + 1
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " * " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                Cols = Trim(MOcor(SincChave, ","))
                If Cols = 0 Then
                    SQL = SQL + SincChave + " = "
                    For AA = 0 To Cols
                         If UCase(SincColuna(AA)) = UCase(SincChave) Then
                            Exit For
                         End If
                    Next AA
                    If SincTipo(AA) <> "DATE" Then
                        SQL = SQL + MSqlStr(TblCons(0))
                    Else
                        SQL = SQL + MSqlDat(TblCons(0))
                    End If
                Else
                    Pos = 1
                    For A = 0 To Cols
                        Mx = InStr(Pos, SincChave, ",")
                        If Mx = 0 Then Mx = Len(SincChave) + 1
                        SQL = SQL + Mid(SincChave, Pos, Mx - Pos) + " = "
                        For AA = 0 To Cols
                              If UCase(SincColuna(AA)) = UCase(Mid(SincChave, Pos, Mx - Pos)) Then
                               Exit For
                            End If
                        Next AA
                        If SincTipo(AA) <> "DATE" Then
                            SQL = SQL + MSqlStr(TblCons(A)) + Chr(13)
                        Else
                            SQL = SQL + MSqlDat(TblCons(A)) + Chr(13)
                        End If
                        Pos = Mx + 1
                        If A <> Cols Then
                            SQL = SQL + " AND " + Chr(13)
                        End If
                    Next A
                End If
                Set TblConsOk = AbreTabela.SqlSELECT(SQL)
                If TblConsOk.EOF Then
                    SQL = "INSERT INTO   " + SincTabela + "@" + ServicoLoja + Chr(13)
                    SQL = SQL + " SELECT " + Chr(13)
                    SQL = SQL + " * " + Chr(13)
                    SQL = SQL + " FROM " + Chr(13)
                    SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    Cols = Trim(MOcor(SincChave, ","))
                    If Cols = 0 Then
                        SQL = SQL + SincChave + " = "
                        For AA = 0 To Cols
                             If UCase(SincColuna(AA)) = UCase(SincChave) Then
                                Exit For
                             End If
                        Next AA
                        If SincTipo(AA) <> "DATE" Then
                           SQL = SQL + MSqlStr(TblCons(0))
                        Else
                           SQL = SQL + MSqlDat(TblCons(0))
                        End If
                    Else
                        Pos = 1
                        For A = 0 To Cols
                            Mx = InStr(Pos, SincChave, ",")
                            If Mx = 0 Then Mx = Len(SincChave) + 1
                            SQL = SQL + Mid(SincChave, Pos, Mx - Pos) + " = "
                            For AA = 0 To Cols
                                  If UCase(SincColuna(AA)) = UCase(Mid(SincChave, Pos, Mx - Pos)) Then
                                   Exit For
                                End If
                            Next AA
                            If SincTipo(AA) <> "DATE" Then
                                SQL = SQL + MSqlStr(TblCons(A)) + Chr(13)
                            Else
                                SQL = SQL + MSqlDat(TblCons(A)) + Chr(13)
                            End If
                            Pos = Mx + 1
                            If A <> Cols Then
                                SQL = SQL + " AND " + Chr(13)
                            End If
                        Next A
                    End If
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsOk = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    If SincDirecao = "0" Or SincDirecao = "2" Then
        '************************************************************************************************************************
        ConectarMatriz
        '************************************************************************************************************************
        LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [ANALISANDO]      DA FILIAL PARA A MATRIZ")
        DoEvents
        '************************************************************************************************************************
        SQL = "DROP TABLE TxRx.Sincronismo"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = "CREATE TABLE TxRx.Sincronismo " + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " AS " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " /*+ APPEND */ " + Chr(13)
        SQL = SQL + " " + SincChave + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
        If Len(SincWHERE) > 10 Then SQL = SQL + " " + Replace(UCase(SincWHERE), UCase(SincTabela), SincTabela + "@" + ServicoLoja) + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " MINUS " + Chr(13)
        '************************************************************************************************************************
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " /*+ APPEND */ " + Chr(13)
        SQL = SQL + " " + SincChave + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
        If Len(SincWHERE) > 10 Then SQL = SQL + " " + Replace(UCase(SincWHERE), UCase(SincTabela), SincTabela + "@" + ServicoMatriz)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [INCLUINDO]       DA FILIAL PARA A MATRIZ")
        DoEvents
        '************************************************************************************************************************
        SQL = "SELECT " + SincChave + " FROM TxRx.Sincronismo ORDER BY " + SincChave
        Termometro.Visible = True
        Termometro.Value = 0
        Termometro.Max = PSqlCount(SQL)
        '************************************************************************************************************************
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Termometro.Value = Termometro.Value + 1
                '****************************************************************************************************************
                SQL = " SELECT " + Chr(13)
                SQL = SQL + " * " + Chr(13)
                SQL = SQL + " FROM " + Chr(13)
                SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
                SQL = SQL + " WHERE " + Chr(13)
                Cols = Trim(MOcor(SincChave, ","))
                If Cols = 0 Then
                    SQL = SQL + SincChave + " = "
                    For AA = 0 To Cols
                         If UCase(SincColuna(AA)) = UCase(SincChave) Then
                            Exit For
                         End If
                    Next AA
                    If SincTipo(AA) <> "DATE" Then
                         SQL = SQL + MSqlStr(TblCons(0))
                    Else
                        SQL = SQL + MSqlDat(TblCons(0))
                    End If
                Else
                    Pos = 1
                    Okk = True
                    For A = 0 To Cols
                        Mx = InStr(Pos, SincChave, ",")
                        If Mx = 0 Then Mx = Len(SincChave) + 1: Okk = False
                        SQL = SQL + Mid(SincChave, Pos, Mx - Pos) + " = "
                        For AA = 0 To Cols
                              If UCase(SincColuna(AA)) = UCase(Mid(SincChave, Pos, Mx - Pos)) Then
                               Exit For
                            End If
                        Next AA
                        If SincTipo(AA) <> "DATE" Then
                            SQL = SQL + MSqlStr(TblCons(A)) + Chr(13)
                        Else
                            SQL = SQL + MSqlDat(TblCons(A)) + Chr(13)
                        End If
                        Pos = Mx + 1
                        If A <> Cols And Okk = True Then
                            SQL = SQL + " AND " + Chr(13)
                        End If
                    Next A
                End If
                Set TblConsOk = AbreTabela.SqlSELECT(SQL)
                If TblConsOk.EOF Then
                    SQL = "INSERT INTO   " + SincTabela + "@" + ServicoMatriz + Chr(13)
                    SQL = SQL + " SELECT " + Chr(13)
                    SQL = SQL + " * " + Chr(13)
                    SQL = SQL + " FROM " + Chr(13)
                    SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
                    SQL = SQL + " WHERE " + Chr(13)
                    Cols = Trim(MOcor(SincChave, ","))
                    If Cols = 0 Then
                        SQL = SQL + SincChave + " = "
                        For AA = 0 To Cols
                             If UCase(SincColuna(AA)) = UCase(SincChave) Then
                                Exit For
                             End If
                        Next AA
                        If SincTipo(AA) <> "DATE" Then
                           SQL = SQL + MSqlStr(TblCons(0))
                        Else
                           SQL = SQL + MSqlDat(TblCons(0))
                        End If
                    Else
                        Pos = 1
                        Okk = True
                        For A = 0 To Cols
                            Mx = InStr(Pos, SincChave, ",")
                            If Mx = 0 Then Mx = Len(SincChave) + 1: Okk = False
                            SQL = SQL + Mid(SincChave, Pos, Mx - Pos) + " = "
                            For AA = 0 To Cols
                                If UCase(SincColuna(AA)) = UCase(Mid(SincChave, Pos, Mx - Pos)) Then
                                   Exit For
                                End If
                            Next AA
                            If SincTipo(AA) <> "DATE" Then
                               SQL = SQL + MSqlStr(TblCons(A)) + Chr(13)
                            Else
                               SQL = SQL + MSqlDat(TblCons(A)) + Chr(13)
                            End If
                            Pos = Mx + 1
                            If A <> Cols And Okk = True Then
                                SQL = SQL + " AND " + Chr(13)
                            End If
                        Next A
                    End If
                    AbreTabela.SqlSELECT (SQL)
                End If
                Set TblConsOk = Nothing
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '************************************************************************************************************************
    End If
End Sub
Private Sub Sincronizacao()
    SincWHERE = SincCondicao
    If SincWHERE <> "" Then SincWHERE = " WHERE " + Chr(13) + Replace(SincWHERE, "##", Empresa) + Chr(13)
    If SincCampoData <> "" Then
        If SincWHERE <> "" Then
            SincWHERE = SincWHERE + " AND " + Chr(13) + SincCampoData + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax)
        Else
            SincWHERE = " WHERE " + Chr(13) + SincCampoData + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax)
        End If
    End If
    '****************************************************************************************************************************
    Dim SincCpo(200)
    Dim SincTipo(200)
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " DATA_TYPE AS Tipo , " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna " + Chr(13)
    SQL = SQL + " FROM DBA_TAB_COLUMNS WHERE " + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + UCase(SincTabela) + AspTip + Chr(13)
    SQL = SQL + " AND OWNER = " + MSqlStr(CaminhoOracle)
    SQL = SQL + " ORDER BY COLUMN_NAME"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SincQtd = 0
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If InStr(UCase(SincChave), UCase(TblCons("Coluna"))) = 0 Then
            SincQtd = SincQtd + 1
            SincCpo(SincQtd) = TblCons("Coluna")
            SincTipo(SincQtd) = TblCons("Tipo")
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If SincDirecao = "0" Or SincDirecao = "1" Then
        '************************************************************************************************************************
        ConectarFilial
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = SincQtd
        Termometro.Visible = True
        '************************************************************************************************************************
        For A = 1 To SincQtd
            Termometro.Value = A: DoEvents
            '********************************************************************************************************************
            If SincTipo(A) = "DATE" Then
                NvlCpo = MSqlDat("01/01/01")
            Else
                NvlCpo = "'0'"
            End If
            '********************************************************************************************************************
            LblArquivo = UCase("SINCRONIZANDO : " + CStr(A) + "/" + CStr(SincQtd) + "    " + SincTabela + "    [" + SincCpo(A) + "]      DA MATRIZ PARA A FILIAL")
            DoEvents
            '********************************************************************************************************************
            SQL = "DROP TABLE TxRx.Sincronismo"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "CREATE TABLE TxRx.Sincronismo " + Chr(13)
            SQL = SQL + " NOLOGGING" + Chr(13)
            SQL = SQL + " AS " + Chr(13)
            SQL = SQL + " ( " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " /*+ APPEND */ " + Chr(13)
            SQL = SQL + " " + SincChave + " , " + Chr(13)
            SQL = SQL + " " + SincCpo(A) + " " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
            If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE
            '********************************************************************************************************************
            SQL = SQL + " MINUS " + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " /*+ APPEND */ " + Chr(13)
            SQL = SQL + " " + SincChave + " , " + Chr(13)
            SQL = SQL + " " + SincCpo(A) + " " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
            If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE
            SQL = SQL + " ) " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE " + SincTabela + "@" + ServicoLoja + " SET" + Chr(13)
            SQL = SQL + " " + SincCpo(A) + " = (SELECT TxRx.Sincronismo." + SincCpo(A) + " FROM" + Chr(13)
            SQL = SQL + "               TxRx.Sincronismo  " + Chr(13)
            SQL = SQL + "               WHERE" + Chr(13)
            SQL = SQL + "               TxRx.Sincronismo."
            SincChaveCpo = ""
            For Tam = 1 To Len(SincChave)
                If Mid(SincChave, Tam, 1) = "," Then
                    SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
                    SQL = SQL + "               AND" + Chr(13)
                    SQL = SQL + "               TxRx.Sincronismo."
                    SincChaveCpo = ""
                Else
                    SQL = SQL + Mid(SincChave, Tam, 1)
                    SincChaveCpo = SincChaveCpo + Mid(SincChave, Tam, 1)
                End If
            Next Tam
            SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
            SQL = SQL + "                AND" + Chr(13)
            SQL = SQL + "                NVL(" + SincTabela + "." + SincCpo(A) + "," + NvlCpo + ") <> NVL(TxRx.Sincronismo." + SincCpo(A) + "," + NvlCpo + "))" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " EXISTS (SELECT 1 FROM TxRx.Sincronismo " + Chr(13)
            SQL = SQL + "                WHERE" + Chr(13)
            SQL = SQL + "               TxRx.Sincronismo."
            SincChaveCpo = ""
            For Tam = 1 To Len(SincChave)
                If Mid(SincChave, Tam, 1) = "," Then
                    SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
                    SQL = SQL + "               AND" + Chr(13)
                    SQL = SQL + "               TxRx.Sincronismo."
                    SincChaveCpo = ""
                Else
                    SQL = SQL + Mid(SincChave, Tam, 1)
                    SincChaveCpo = SincChaveCpo + Mid(SincChave, Tam, 1)
                End If
            Next Tam
            SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
            SQL = SQL + "                AND" + Chr(13)
            SQL = SQL + "                NVL(" + SincTabela + "." + SincCpo(A) + "," + NvlCpo + ") <> NVL(TxRx.Sincronismo." + SincCpo(A) + "," + NvlCpo + "))"
            AbreTabela.SqlSELECT (SQL)
        Next A
    End If '************************************************************************************************************************
    If SincDirecao = "0" Or SincDirecao = "2" Then
        '************************************************************************************************************************
        ConectarMatriz
        '************************************************************************************************************************
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = SincQtd
        Termometro.Visible = True
        '************************************************************************************************************************
        For A = 1 To SincQtd
            Termometro.Value = A: DoEvents
            '********************************************************************************************************************
            If SincTipo(A) = "DATE" Then
                NvlCpo = MSqlDat("01/01/01")
            Else
                NvlCpo = "'0'"
            End If
            '********************************************************************************************************************
            LblArquivo = UCase("SINCRONIZANDO : " + CStr(A) + "/" + CStr(SincQtd) + "    " + SincTabela + "    [" + SincCpo(A) + "]      DA FILIAL PARA A MATRIZ")
            DoEvents
            '********************************************************************************************************************
            SQL = "DROP TABLE TxRx.Sincronismo"
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "CREATE TABLE TxRx.Sincronismo " + Chr(13)
            SQL = SQL + " NOLOGGING" + Chr(13)
            SQL = SQL + " AS " + Chr(13)
            SQL = SQL + " ( " + Chr(13)
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " /*+ APPEND */ " + Chr(13)
            SQL = SQL + " " + SincChave + " , " + Chr(13)
            SQL = SQL + " " + SincCpo(A) + " " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
            If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " MINUS " + Chr(13)
            '********************************************************************************************************************
            SQL = SQL + " SELECT " + Chr(13)
            SQL = SQL + " /*+ APPEND */ " + Chr(13)
            SQL = SQL + " " + SincChave + " , " + Chr(13)
            SQL = SQL + " " + SincCpo(A) + " " + Chr(13)
            SQL = SQL + " FROM " + Chr(13)
            SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
            If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE
            SQL = SQL + " ) " + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE " + SincTabela + "@" + ServicoMatriz + " SET" + Chr(13)
            SQL = SQL + " " + SincCpo(A) + " = (SELECT TxRx.Sincronismo." + SincCpo(A) + " FROM" + Chr(13)
            SQL = SQL + "               TxRx.Sincronismo  " + Chr(13)
            SQL = SQL + "               WHERE" + Chr(13)
            SQL = SQL + "               TxRx.Sincronismo."
            SincChaveCpo = ""
            For Tam = 1 To Len(SincChave)
                If Mid(SincChave, Tam, 1) = "," Then
                    SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
                    SQL = SQL + "               AND" + Chr(13)
                    SQL = SQL + "               TxRx.Sincronismo."
                    SincChaveCpo = ""
                Else
                    SQL = SQL + Mid(SincChave, Tam, 1)
                    SincChaveCpo = SincChaveCpo + Mid(SincChave, Tam, 1)
                End If
            Next Tam
            SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
            SQL = SQL + "                AND" + Chr(13)
            SQL = SQL + "                NVL(" + SincTabela + "." + SincCpo(A) + "," + NvlCpo + ") <> NVL(TxRx.Sincronismo." + SincCpo(A) + "," + NvlCpo + "))" + Chr(13)
            SQL = SQL + " WHERE" + Chr(13)
            SQL = SQL + " EXISTS (SELECT 1 FROM TxRx.Sincronismo " + Chr(13)
            SQL = SQL + "                WHERE" + Chr(13)
            SQL = SQL + "               TxRx.Sincronismo."
            SincChaveCpo = ""
            For Tam = 1 To Len(SincChave)
                If Mid(SincChave, Tam, 1) = "," Then
                    SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
                    SQL = SQL + "               AND" + Chr(13)
                    SQL = SQL + "               TxRx.Sincronismo."
                    SincChaveCpo = ""
                Else
                    SQL = SQL + Mid(SincChave, Tam, 1)
                    SincChaveCpo = SincChaveCpo + Mid(SincChave, Tam, 1)
                End If
            Next Tam
            SQL = SQL + " = " + SincTabela + "." + SincChaveCpo + Chr(13)
            SQL = SQL + "                AND" + Chr(13)
            SQL = SQL + "                NVL(" + SincTabela + "." + SincCpo(A) + "," + NvlCpo + ") <> NVL(TxRx.Sincronismo." + SincCpo(A) + "," + NvlCpo + "))"
            AbreTabela.SqlSELECT (SQL)
        Next A
    End If
End Sub
Private Sub SincronizacaoReserva()
    '****************************************************************************************************************************
    TestarEstrutura
    '****************************************************************************************************************************
    LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [ANALISANDO]      ENTRE MATRIZ E FILIAL")
    DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE TxRx.Sincronismo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE TxRx.Sincronismo " + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " StCtl = " + AspTip + "R" + AspTip + Chr(13)
    SQL = SQL + " INTERSECT " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " StCtl = " + AspTip + "R" + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [LIMPANDO]      AJUSTANDO MATRIZ")
    DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + SincTabela + "@" + ServicoMatriz + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [INCLUINDO]      INCLUINDO MATRIZ")
    DoEvents
    '****************************************************************************************************************************
    SQL = "INSERT INTO  " + SincTabela + "@" + ServicoMatriz + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + Usuariooracle + ".Sincronismo " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [LIMPANDO]      AJUSTANDO FILIAL")
    DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + SincTabela + "@" + ServicoLoja + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblArquivo = UCase("SINCRONIZANDO " + SincTabela + "    [INCLUINDO]      INCLUINDO FILIAL")
    DoEvents
    '****************************************************************************************************************************
    SQL = "INSERT INTO  " + SincTabela + "@" + ServicoLoja + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + Usuariooracle + ".Sincronismo " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub SincronizacaoTodos()
    Termometro.Visible = False
    '****************************************************************************************************************************
    SincWHERE = SincCondicao
    If SincWHERE <> "" Then SincWHERE = " WHERE " + Chr(13) + Replace(SincWHERE, "##", Empresa) + Chr(13)
    If SincCampoData <> "" Then
        If SincWHERE <> "" Then
            SincWHERE = SincWHERE + " AND " + Chr(13) + SincCampoData + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax)
        Else
            SincWHERE = " WHERE " + Chr(13) + SincCampoData + " BETWEEN " + MSqlDat(TxtDtMin) + " AND " + MSqlDat(TxtDtMax)
        End If
    End If
    '****************************************************************************************************************************
    Dim SincCpo(200)
    Dim SincTipo(200)
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " DATA_TYPE AS Tipo , " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS Coluna " + Chr(13)
    SQL = SQL + " FROM DBA_TAB_COLUMNS WHERE " + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + UCase(SincTabela) + AspTip + Chr(13)
    SQL = SQL + " AND OWNER = " + MSqlStr(CaminhoOracle)
    SQL = SQL + " ORDER BY COLUMN_NAME"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SincQtd = 0
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If InStr(UCase(SincChave), UCase(TblCons("Coluna"))) = 0 Then
            SincQtd = SincQtd + 1
            SincCpo(SincQtd) = TblCons("Coluna")
            SincTipo(SincQtd) = TblCons("Tipo")
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    If SincDirecao = "0" Or SincDirecao = "1" Then
        '************************************************************************************************************************
         If SincTipo(A) = "DATE" Then
             NvlCpo = MSqlDat("01/01/01")
         Else
             NvlCpo = "'0'"
         End If
         '********************************************************************************************************************
         LblArquivo = UCase("SINCRONIZANDO :    " + SincTabela + " DA MATRIZ PARA A FILIAL")
         DoEvents
         '********************************************************************************************************************
         SQL = "DROP TABLE TxRx.Sincronismo"
         AbreTabela.SqlSELECT (SQL)
         '********************************************************************************************************************
         SQL = "CREATE TABLE TxRx.Sincronismo " + Chr(13)
         SQL = SQL + " NOLOGGING" + Chr(13)
         SQL = SQL + " AS " + Chr(13)
         SQL = SQL + " ( " + Chr(13)
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + " /*+ APPEND */ " + Chr(13)
         SQL = SQL + " * " + Chr(13)
         SQL = SQL + " FROM " + Chr(13)
         SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
         If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE
         '********************************************************************************************************************
         SQL = SQL + " MINUS " + Chr(13)
         '********************************************************************************************************************
         SQL = SQL + " SELECT " + Chr(13)
         SQL = SQL + " /*+ APPEND */ " + Chr(13)
         SQL = SQL + " * " + Chr(13)
         SQL = SQL + " FROM " + Chr(13)
         SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
         If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE
         SQL = SQL + " ) " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        LblArquivo = UCase("DESATIVANDO RESTRIÇÕES DA FILIAL :     " + SincTabela)
        DoEvents
        '********************************************************************************************************************
        SQL = " SELECT Es,TB,FK FROM (" + Chr(13)
        SQL = SQL + "           SELECT C.TABLE_NAME AS TB," + Chr(13)
        SQL = SQL + "           C.Owner AS ES," + Chr(13)
        SQL = SQL + "           C.Constraint_Name AS FK," + Chr(13)
        SQL = SQL + "           C.Constraint_Type," + Chr(13)
        SQL = SQL + "           C.Status," + Chr(13)
        SQL = SQL + "           F.TABLE_NAME" + Chr(13)
        SQL = SQL + "           FROM ALL_Constraints C," + Chr(13)
        SQL = SQL + "           ALL_Constraints F" + Chr(13)
        SQL = SQL + "           WHERE C.Constraint_Type IN ('R')" + Chr(13)
        SQL = SQL + "           AND C.R_Constraint_Name(+) = F.Constraint_Name" + Chr(13)
        SQL = SQL + "           AND F.TABLE_NAME = " + MSqlStr(UCase(SincTabela)) + Chr(13)
        SQL = SQL + "           ORDER BY C.TABLE_NAME" + Chr(13)
        SQL = SQL + "          )"
        Set TblConsFk = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsFk.EOF) Then
            TblConsFk.MoveFirst
            While Not (TblConsFk.EOF)
               SQL = " ALTER TABLE " + TblConsFk("ES") + "." + TblConsFk("TB") + " DISABLE Constraint " + TblConsFk("FK")
               AbreTabela.SqlSELECT (SQL)
               TblConsFk.MoveNext
            Wend
        End If
        Set TblConsFk = Nothing
         SQL = "DELETE " + SincTabela + "@" + ServicoLoja + Chr(13)
         SQL = SQL + " WHERE" + Chr(13)
         SQL = SQL + " " + SincChave + " IN (SELECT " + SincChave + " FROM TxRx.Sincronismo)"
         AbreTabela.SqlSELECT (SQL)
         '********************************************************************************************************************
         SQL = "INSERT INTO " + SincTabela + "@" + ServicoLoja + Chr(13)
         SQL = SQL + " SELECT * FROM TxRx.Sincronismo"
         AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        LblArquivo = UCase("ATIVANDO RESTRIÇÕES DA FILIAL :     " + SincTabela)
        DoEvents
        '********************************************************************************************************************
        SQL = " SELECT Es,TB,FK FROM (" + Chr(13)
        SQL = SQL + "           SELECT C.TABLE_NAME AS TB," + Chr(13)
        SQL = SQL + "           C.Owner AS ES," + Chr(13)
        SQL = SQL + "           C.Constraint_Name AS FK," + Chr(13)
        SQL = SQL + "           C.Constraint_Type," + Chr(13)
        SQL = SQL + "           C.Status," + Chr(13)
        SQL = SQL + "           F.TABLE_NAME" + Chr(13)
        SQL = SQL + "           FROM ALL_Constraints C," + Chr(13)
        SQL = SQL + "           ALL_Constraints F" + Chr(13)
        SQL = SQL + "           WHERE C.Constraint_Type IN ('R')" + Chr(13)
        SQL = SQL + "           AND C.R_Constraint_Name(+) = F.Constraint_Name" + Chr(13)
        SQL = SQL + "           AND F.TABLE_NAME = " + MSqlStr(UCase(SincTabela)) + Chr(13)
        SQL = SQL + "           ORDER BY C.TABLE_NAME" + Chr(13)
        SQL = SQL + "          )"
        Set TblConsFk = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsFk.EOF) Then
            TblConsFk.MoveFirst
            While Not (TblConsFk.EOF)
               SQL = " ALTER TABLE " + TblConsFk("ES") + "." + TblConsFk("TB") + " ENABLE Constraint " + TblConsFk("FK")
               AbreTabela.SqlSELECT (SQL)
               TblConsFk.MoveNext
            Wend
        End If
        Set TblConsFk = Nothing
    End If
    '************************************************************************************************************************
    If SincDirecao = "0" Or SincDirecao = "2" Then
        '********************************************************************************************************************
        ConectarMatriz
        '********************************************************************************************************************
        If SincTipo(A) = "DATE" Then
            NvlCpo = MSqlDat("01/01/01")
        Else
            NvlCpo = "'0'"
        End If
        '********************************************************************************************************************
        LblArquivo = UCase("SINCRONIZANDO :     " + SincTabela + "  DA FILIAL PARA A MATRIZ")
        DoEvents
        '********************************************************************************************************************
        SQL = "DROP TABLE TxRx.Sincronismo"
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        SQL = "CREATE TABLE TxRx.Sincronismo " + Chr(13)
        SQL = SQL + " NOLOGGING" + Chr(13)
        SQL = SQL + " AS " + Chr(13)
        SQL = SQL + " ( " + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " /*+ APPEND */ " + Chr(13)
        SQL = SQL + " *" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + SincTabela + "@" + ServicoLoja + Chr(13)
        If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + " MINUS " + Chr(13)
        '********************************************************************************************************************
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " /*+ APPEND */ " + Chr(13)
        SQL = SQL + " *" + Chr(13)
        SQL = SQL + " FROM " + Chr(13)
        SQL = SQL + " " + SincTabela + "@" + ServicoMatriz + Chr(13)
        If Len(SincWHERE) > 10 Then SQL = SQL + " " + SincWHERE
        SQL = SQL + " ) " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        Arquivo.BeginTrans
        '********************************************************************************************************************
        SQL = "DELETE " + SincTabela + "@" + ServicoMatriz + Chr(13)
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " " + SincChave + " IN (SELECT " + SincChave + " FROM TxRx.Sincronismo)"
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        SQL = "INSERT INTO " + SincTabela + "@" + ServicoMatriz + Chr(13)
        SQL = SQL + " SELECT * FROM TxRx.Sincronismo"
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        Arquivo.CommitTrans
        '********************************************************************************************************************
    End If
End Sub
Private Sub TestarEstrutura()
    LblArquivo = UCase("ANALISANDO A ESTRUTURA DA TABELA  [" + SincTabela + "] ")
    DoEvents
    '****************************************************************************************************************************
    Dim SincCpoMatriz(200)
    Dim SincCpoLoja(200)
    Dim SincCpoColMatriz(200)
    Dim SincCpoColLoja(200)
    '****************************************************************************************************************************
    SQL = " SELECT Es,TB,FK FROM (" + Chr(13)
    SQL = SQL + "           SELECT C.TABLE_NAME AS TB," + Chr(13)
    SQL = SQL + "           C.Owner AS ES," + Chr(13)
    SQL = SQL + "           C.Constraint_Name AS FK," + Chr(13)
    SQL = SQL + "           C.Constraint_Type," + Chr(13)
    SQL = SQL + "           C.Status," + Chr(13)
    SQL = SQL + "           F.TABLE_NAME" + Chr(13)
    SQL = SQL + "           FROM ALL_Constraints C," + Chr(13)
    SQL = SQL + "           ALL_Constraints F" + Chr(13)
    SQL = SQL + "           WHERE C.Constraint_Type IN ('R')" + Chr(13)
    SQL = SQL + "           AND C.R_Constraint_Name(+) = F.Constraint_Name" + Chr(13)
    SQL = SQL + "           AND F.TABLE_NAME = " + MSqlStr(UCase(SincTabela)) + Chr(13)
    SQL = SQL + "           AND C.Status = " + MSqlStr("DISABLED") + Chr(13)
    SQL = SQL + "           ORDER BY C.TABLE_NAME" + Chr(13)
    SQL = SQL + "          )"
    Set TblConsFk = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsFk.EOF) Then
        TblConsFk.MoveFirst
        While Not (TblConsFk.EOF)
           SQL = " ALTER TABLE " + TblConsFk("ES") + "." + TblConsFk("TB") + " ENABLE Constraint " + TblConsFk("FK")
           AbreTabela.SqlSELECT (SQL)
           TblConsFk.MoveNext
        Wend
    End If
    Set TblConsFk = Nothing
    '********************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS ColunaNome ,"
    SQL = SQL + " OWNER||COLUMN_NAME||DATA_TYPE||NULLABLE||TO_CHAR(DATA_LENGTH)||TO_CHAR(DATA_PRECISION)||TO_CHAR(DATA_SCALE)  AS Coluna ,DATA_TYPE  AS Tipo"
    SQL = SQL + " FROM DBA_TAB_COLUMNS" + "@" + ServicoMatriz + " WHERE " + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + UCase(SincTabela) + AspTip + Chr(13)
    SQL = SQL + " AND OWNER = " + MSqlStr(CaminhoOracle)
    SQL = SQL + " ORDER BY COLUMN_ID"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SincQtd = 0
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        If UCase(SincChave) <> UCase(TblCons("Coluna")) Then
            SincColuna(SincQtd) = TblCons("ColunaNome")
            SincTipo(SincQtd) = TblCons("Tipo")
            SincQtd = SincQtd + 1
            SincCpoMatriz(SincQtd) = TblCons("Coluna")
            SincCpoColMatriz(SincQtd) = TblCons("ColunaNome")
        End If
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " COLUMN_NAME  AS ColunaNome ,"
    SQL = SQL + " OWNER||COLUMN_NAME||DATA_TYPE||NULLABLE||TO_CHAR(DATA_LENGTH)||TO_CHAR(DATA_PRECISION)||TO_CHAR(DATA_SCALE)  AS Coluna "
    SQL = SQL + " FROM DBA_TAB_COLUMNS" + "@" + ServicoLoja + " WHERE " + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + UCase(SincTabela) + AspTip + Chr(13)
    SQL = SQL + " AND OWNER = " + MSqlStr(CaminhoOracle)
    SQL = SQL + " ORDER BY COLUMN_ID"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    SincQtd = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            If UCase(SincChave) <> UCase(TblCons("Coluna")) Then
                SincQtd = SincQtd + 1
                SincCpoLoja(SincQtd) = TblCons("Coluna")
                SincCpoColLoja(SincQtd) = TblCons("ColunaNome")
            End If
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    EstruturaOk = True
    Ms = "---------------------------------------------------------------------------------------" + Chr(13)
    Ms = Ms + "VERIFIQUE ESTRUTURA DA TABELA   [" + UCase(SincTabela) + "]" + Chr(13)
    Ms = Ms + "SEQUENCIA,PROPRIETARIO DA TABELA,TIPO,TAMANHO,NULO" + Chr(13)
    Ms = Ms + "---------------------------------------------------------------------------------------" + Chr(13)
    For A = 1 To 200
        If SincCpoMatriz(A) <> SincCpoLoja(A) Then
            Ms = Ms + "COLUNA : " + Right("000" + CStr(A), 3) + "         " + Left(ServicoMatriz + Space(30), 30) + SincCpoColMatriz(A) + Chr(13)
            Ms = Ms + "COLUNA : " + Right("000" + CStr(A), 3) + "         " + Left(ServicoLoja + Space(30), 30) + SincCpoColLoja(A) + Chr(13) + Chr(13)
            EstruturaOk = False
        End If
    Next A
    If EstruturaOk = False Then
        MsgBox Ms, vbCritical, "URGENTE !!!"
    '    End
    End If
    '****************************************************************************************************************************
    LblArquivo = UCase("ANALISANDO AS RESTRIÇÕES DA TABELA  [" + SincTabela + "] ")
    DoEvents
    '****************************************************************************************************************************
    SQL = "(SELECT" + Chr(13)
    SQL = SQL + " CONSTRAINT_NAME,R_CONSTRAINT_NAME,STATUS" + Chr(13)
    SQL = SQL + " FROM ALL_CONSTRAINTS@" + ServicoMatriz + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + SincTabela + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CONSTRAINT_TYPE IN(" + AspTip + "R" + AspTip + "," + AspTip + "P" + AspTip + "," + AspTip + "U" + AspTip + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER = " + MSqlStr(CaminhoOracle) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " MINUS " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " CONSTRAINT_NAME,R_CONSTRAINT_NAME,STATUS" + Chr(13)
    SQL = SQL + " FROM ALL_CONSTRAINTS@" + ServicoLoja + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + SincTabela + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CONSTRAINT_TYPE IN(" + AspTip + "R" + AspTip + "," + AspTip + "P" + AspTip + "," + AspTip + "U" + AspTip + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER = " + MSqlStr(CaminhoOracle) + Chr(13)
    SQL = SQL + " )" + Chr(13)
    '****************************************************************************************************************************
    Set TblConsFk = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsFk.EOF) Then
        EstruturaOk = True
        Ms = "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------" + Chr(13)
        Ms = Ms + "VERIFIQUE RESTRIÇÕES NA FILIAL DA TABELA   [" + UCase(SincTabela) + "]" + Chr(13)
        Ms = Ms + "NOME,PK,FK,UK,DESATIVAR E TABELAS REFERÊNCIADAS ..." + Chr(13)
        Ms = Ms + "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------" + Chr(13)
        TblConsFk.MoveFirst
        While Not (TblConsFk.EOF)
            Ms = Ms + TblConsFk(0) + "/" + TblConsFk(1) + Chr(13)
            EstruturaOk = False
            TblConsFk.MoveNext
        Wend
        Set TblConsFk = Nothing
    End If
    Set TblConsFk = Nothing
    '****************************************************************************************************************************
    SQL = " (SELECT" + Chr(13)
    SQL = SQL + " CONSTRAINT_NAME,R_CONSTRAINT_NAME,STATUS" + Chr(13)
    SQL = SQL + " FROM ALL_CONSTRAINTS@" + ServicoLoja + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + SincTabela + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CONSTRAINT_TYPE IN(" + AspTip + "R" + AspTip + "," + AspTip + "P" + AspTip + "," + AspTip + "U" + AspTip + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER = " + MSqlStr(CaminhoOracle) + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " MINUS " + Chr(13)
    '****************************************************************************************************************************
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " CONSTRAINT_NAME,R_CONSTRAINT_NAME,STATUS" + Chr(13)
    SQL = SQL + " FROM ALL_CONSTRAINTS@" + ServicoMatriz + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " TABLE_NAME = " + AspTip + SincTabela + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " CONSTRAINT_TYPE IN(" + AspTip + "R" + AspTip + "," + AspTip + "P" + AspTip + "," + AspTip + "U" + AspTip + ")" + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " OWNER = " + MSqlStr(CaminhoOracle) + Chr(13)
    SQL = SQL + " )"
    '****************************************************************************************************************************
    Set TblConsFk = AbreTabela.SqlSELECT(SQL)
    Ms = ""
    If Not (TblConsFk.EOF) Then
        If EstruturaOk = True Then
            Ms = Ms + "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------" + Chr(13)
            Ms = Ms + "VERIFIQUE RESTRIÇÕES NA MATRIZ DA TABELA   [" + UCase(SincTabela) + "]" + Chr(13)
            Ms = Ms + "NOME,PK,FK,UK,DESATIVAR E TABELAS REFERÊNCIADAS ..." + Chr(13)
            Ms = Ms + "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------" + Chr(13)
        Else
            Ms = Ms + Chr(13) + Chr(13)
            Ms = Ms + "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------" + Chr(13)
            Ms = Ms + "VERIFIQUE RESTRIÇÕES NA MATRIZ DA TABELA   [" + UCase(SincTabela) + "]" + Chr(13)
            Ms = Ms + "--------------------------------------------------------------------------------------------------------------------------------------------------------------------------" + Chr(13)
        End If
        TblConsFk.MoveFirst
        While Not (TblConsFk.EOF)
            Ms = Ms + MNull(TblConsFk(0)) + "/" + MNull(TblConsFk(1)) + Chr(13)
            EstruturaOk = False
            TblConsFk.MoveNext
        Wend
        Set TblConsFk = Nothing
        If EstruturaOk = False Then
            MsgBox Ms, vbCritical, "URGENTE !!!"
         '   End
        End If
    End If
End Sub
'************************************************************************************************************************************
Private Sub ConectarMatriz()
        LblArquivo = UCase("FAZENDO CONEXÃO COM A : " + ServicoOracle)
        DoEvents
        '****************************************************************************************************************************
        Arquivo.Close
        '****************************************************************************************************************************
        Conn = "Provider=OraOLEDB.Oracle.1;Password = T7X3R0X ;Persist Security Info=True;User ID = TxRx ;Data Source=" + ServicoOracle
        Set Arquivo = New Connection
        With Arquivo
            .ConnectionString = Conn
            .CursorLocation = adUseServer
            .Open
        End With
        '****************************************************************************************************************************
        Set Comando = New Command
        '****************************************************************************************************************************
End Sub
'************************************************************************************************************************************
Private Sub ConectarFilial()
        LblArquivo = UCase("FAZENDO CONEXÃO COM A : " + ServicoLoja)
        DoEvents
        '****************************************************************************************************************************
        Arquivo.Close
        '****************************************************************************************************************************
        Conn = "Provider=OraOLEDB.Oracle.1;Password = T7X3R0X ;Persist Security Info=True;User ID = TxRx ;Data Source=" + ServicoLoja
        Set Arquivo = New Connection
        With Arquivo
            .ConnectionString = Conn
            .CursorLocation = adUseServer
            .Open
        End With
        '****************************************************************************************************************************
        Set Comando = New Command
        '****************************************************************************************************************************
End Sub
'************************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    ServerOk = ""
    '****************************************************************************************************************************
    Ativar = "C:\INTEGRADO\" + CaminhoOracle + "\Menu\Menu.Exe"
    '****************************************************************************************************************************
    FecharLiberacao (Ativar)
    '****************************************************************************************************************************
    Arquivo.Close
    '****************************************************************************************************************************
    End
End Sub
