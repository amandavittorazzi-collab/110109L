VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContRateio 
   Caption         =   "Cadastro de Rateio de Centro de Custo"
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
   Icon            =   "FrmContRateio.frx":0000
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
      Top             =   390
      Width           =   11355
      Begin VB.Frame FraRateioPrincipal 
         Caption         =   "FraRateioPrincipal"
         Height          =   3105
         Left            =   390
         TabIndex        =   4
         Top             =   1260
         Width           =   10500
         Begin VB.Frame FraRateio 
            Caption         =   "FraRateio"
            Height          =   2800
            Left            =   100
            TabIndex        =   5
            Top             =   150
            Width           =   10300
            Begin VB.HScrollBar ScrollRateio 
               Height          =   255
               LargeChange     =   1100
               Left            =   2130
               Max             =   6010
               Min             =   60
               SmallChange     =   600
               TabIndex        =   9
               Top             =   2340
               Value           =   100
               Width           =   7995
            End
            Begin VB.Frame FraRateioBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   6
               Top             =   2300
               Width           =   950
               Begin Threed.SSCommand CmdRateio 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   7
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmContRateio.frx":030A
               End
               Begin Threed.SSCommand CmdRateio 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   8
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmContRateio.frx":0624
               End
            End
            Begin VB.Frame FraRateioBase 
               Caption         =   "FraRateioBase"
               Height          =   2100
               Left            =   500
               TabIndex        =   17
               Top             =   120
               Width           =   9600
               Begin VB.Frame FraRateioNavega 
                  Caption         =   "FraRateioNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   19
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridRateio 
                     Bindings        =   "FrmContRateio.frx":077E
                     Height          =   1420
                     Left            =   100
                     TabIndex        =   10
                     Top             =   250
                     Width           =   13200
                     _ExtentX        =   23283
                     _ExtentY        =   2514
                     _Version        =   393216
                     AllowUpdate     =   0   'False
                     BackColor       =   -2147483633
                     BorderStyle     =   0
                     HeadLines       =   1
                     RowHeight       =   15
                     FormatLocked    =   -1  'True
                     BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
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
                     ColumnCount     =   3
                     BeginProperty Column00 
                        DataField       =   "CCusto"
                        Caption         =   "C.Custo"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   0
                           Format          =   ""
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   0
                        EndProperty
                     EndProperty
                     BeginProperty Column01 
                        DataField       =   "Nome"
                        Caption         =   "Nome"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   0
                           Format          =   ""
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   0
                        EndProperty
                     EndProperty
                     BeginProperty Column02 
                        DataField       =   "Rateio"
                        Caption         =   "    ( % )"
                        BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                           Type            =   1
                           Format          =   "0,000"
                           HaveTrueFalseNull=   0
                           FirstDayOfWeek  =   0
                           FirstWeekOfYear =   0
                           LCID            =   1046
                           SubFormatType   =   1
                        EndProperty
                     EndProperty
                     SplitCount      =   1
                     BeginProperty Split0 
                        ScrollBars      =   0
                        BeginProperty Column00 
                           Alignment       =   2
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   900,284
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   4305,26
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   750,047
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraRateioDados 
                  Caption         =   "                                                                                           FraRateioDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   18
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridRateio 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     TabIndex        =   13
                     ToolTipText     =   "Maior ou Igual a 100% assumirá comissão do Pedido"
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridRateio 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     Locked          =   -1  'True
                     TabIndex        =   12
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridRateio 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   11
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdRateioFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContRateio.frx":0796
               Style           =   1  'Graphical
               TabIndex        =   20
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdRateioPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContRateio.frx":1060
               Style           =   1  'Graphical
               TabIndex        =   21
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdRateioNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContRateio.frx":192A
               Style           =   1  'Graphical
               TabIndex        =   22
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdRateioLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmContRateio.frx":21F4
               Style           =   1  'Graphical
               TabIndex        =   23
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
         End
      End
      Begin VB.TextBox TxtRedutor 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1230
         MaxLength       =   10
         TabIndex        =   2
         Top             =   300
         Width           =   690
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   15
         Top             =   5130
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10740
         Top             =   4560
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
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":2ABE
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":2DDA
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":30F6
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":3412
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":3CEE
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":400A
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":445E
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":48B2
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmContRateio.frx":4BCE
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10000
         TabIndex        =   14
         ToolTipText     =   "EFETIVAR"
         Top             =   4500
         Width           =   540
         _Version        =   65536
         _ExtentX        =   952
         _ExtentY        =   952
         _StockProps     =   78
         Picture         =   "FrmContRateio.frx":4EE8
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Conta :"
         Height          =   210
         Left            =   495
         TabIndex        =   1
         Top             =   300
         Width           =   510
      End
      Begin VB.Label LblRedutorDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1995
         TabIndex        =   3
         Top             =   300
         Width           =   5835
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
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmContRateio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Codigo As String
Dim Opcao As String
Dim TabelaCriada As String
Dim TblContPlano As Recordset
Dim TblContPlanoAux As Recordset
'******************* Rateio ********************************
Dim ColunaRateioSel As String
Dim WithEvents TblGridContRateio As Recordset
Attribute TblGridContRateio.VB_VarHelpID = -1
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '******************* Rateio ********************************
    TabelaTmp = "ContRateioTmp"
    IndiceTmp = "Empresa,Redutor,CCusto"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
       MsgBox "Tabela não criada.", vbCritical, TabelaTmp
       End
    End If
    '******************* Rateio ********************************
    Set TblGridContRateio = New Recordset
    '***********************************************************
    PosicionarGrid
    Me.Show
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
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Limpa_Campos
    Desativa_Campos
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtRedutor.Enabled = True
    FraRateioPrincipal.Enabled = True
    CmdOkEfetivar.Visible = True
End Sub
Private Sub Desativa_Campos()
    TxtRedutor.Enabled = False
    FraRateioPrincipal.Enabled = False
    CmdOkEfetivar.Visible = False
End Sub
Private Sub Ler_Tabela()
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TabelaCriada = ""
    CriarTabelaTmp
    DisplayRateio
End Sub
Private Sub CriarTabelaTmp()
    If TabelaCriada = TxtRedutor Then Exit Sub
    TabelaCriada = TxtRedutor
'******************* Rateio ********************************
    SQL = "DELETE ContRateioTmp"
    AbreTabela.SqlSELECT (SQL)
'***********************************************************
    SQL = "INSERT INTO ContRateioTmp" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM ContRateio " + Chr(13)
    SQL = SQL + " WHERE Redutor = " + MSqlStr(TxtRedutor)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    '********************************************* RATEIO ***********************************************************************
    SQL = "DELETE ContRateio WHERE Redutor=" + MSqlStr(TxtRedutor)
    SQL = SQL + " AND  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "INSERT INTO ContRateio "
    SQL = SQL + " SELECT * FROM ContRateioTmp WHERE Redutor = " + MSqlStr(TxtRedutor)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
    '********************************************* RATEIO ***********************************************************************
    For A = 0 To 2
        TxtGridRateio(A) = ""
    Next A
    '****************************************************************************************************************************
    SQL = "DELETE ContRateioTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    On Error Resume Next
    TblGridContRateio.Close
    On Error GoTo 0
    If UsuarioBanco = "PG" Then SQL = "SELECT 1" Else SQL = "SELECT 1 FROM DUAL"
    TblGridContRateio.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridRateio.DataSource = TblGridContRateio
    '****************************************************************************************************************************
    TxtRedutor = ""
    LblRedutorDescricao.Caption = ""
    FocoPoint = False
    TxtRedutor.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtRedutor = "" Then TxtRedutor.SetFocus: Exit Sub
    Gravar.Enabled = True
    Gravar.SetFocus
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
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
        OptCodigo.Visible = True
        OptEspecie.Visible = True
        Navega.Visible = True
        OptCodigo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "ContRateio.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Tabalela de Comissões por Redutor"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridContRateio.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub Gravar_Click()
    If Opcao = "A" Then
        '************************************************************************************************************************
        SQL = "SELECT SUM(Rateio) AS Total " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " ContRateioTmp" + " " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Acumulado = TblCons("Total")
        Set TblCons = Nothing
        If Acumulado <> 100 Then
            MsgBox "Percentual Invalido !!!", vbInformation, "Atenção"
            CmdRateio(0).SetFocus
            Exit Sub
        End If
    End If
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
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
Private Sub TxtRedutor_GotFocus()
    MensStatusBar "[F1]-Grid  [F5]-Pl.Ctas"
    TxtRedutor.SelStart = 0
    TxtRedutor.SelLength = Len(TxtRedutor)
    TxtRedutor.BackColor = &H80000016
End Sub
Private Sub TxtRedutor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF5 Or KeyCode = vbKeyF9 Then
        TxtRedutor = ""
        FocoPoint = True
        Set Foco = Me.TxtRedutor
        If KeyCode = vbKeyF5 Then
           FrmGridContPlano.Show
        Else
           FrmGridContRateio.Show
       End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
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
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtRedutor = "" Then
            Limpa_Campos
            Ativa_Botao
            Exit Sub
        End If
        DescricaoRedutor
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRedutor_LostFocus()
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If TxtRedutor <> "" Then
        MascTip = "#####-#": MascCpo = TxtRedutor: Mascara: TxtRedutor = MascRet
        CriarTabelaTmp
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    TxtRedutor.BackColor = &H80000005
    MensStatusBar ""
    If TxtRedutor = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtRedutor)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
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
Private Sub DescricaoRedutor()
    If TxtRedutor = "" Then TxtRedutor.SetFocus
    MascTip = "#####-#": MascCpo = TxtRedutor: Mascara: TxtRedutor = MascRet
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtRedutor)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Redutor = TxtRedutor
        If TblCons("Elementar") <> "E" Then
            Ms = MCenterSt("CONTA : " + Trim(TblCons("Descricao")), 50) + Chr(13) + Chr(13) + MCenterSt("CLASSIFICAÇÃO : " + Trim(TblCons("Classificacao")), 50) + Chr(13) + Chr(13)
            Ms = Ms + MCenterSt("Não é Conta Elementar", 50)
            MsgBox UCase(Ms), vbExclamation, "Atenção"
            TxtRedutor = ""
            TxtRedutor.SetFocus
            Exit Sub
        End If
        Descricao = TblCons("Descricao") + "       CLASSIFICAÇÃO:" + TblCons("Classificacao")
    Else
        LblRedutorDescricao.Caption = ""
        MsgBox "Não Cadastrado", vbExclamation, "Atenção"
        TxtRedutor.SetFocus
        GoTo 100
    End If
    Set TblCons = Nothing
100
    Limpa_Campos
    TxtRedutor = Redutor
    LblRedutorDescricao.Caption = Descricao
    Ler_Tabela
End Sub
Private Sub CmdOkEfetivar_Click()
    Botao_Gravar
End Sub
Private Sub PosicionarGrid()
    '********************************************* RATEIO ***********************************************************************
    PosL = 400
    ScrollRateio.Min = 0
    ScrollRateio.Value = 0
    ScrollRateio.Max = 0
    For A = 0 To 2
        TxtGridRateio(A).Alignment = DBGridRateio.Columns(A).Alignment
        TxtGridRateio(A).Top = 0
        TxtGridRateio(A).Left = PosL
        TxtGridRateio(A).Width = DBGridRateio.Columns(A).Width
        ScrollRateio.Max = ScrollRateio.Max + DBGridRateio.Columns(A).Width
        PosL = PosL + DBGridRateio.Columns(A).Width
    Next A
    '****************************************************************************************************************************
    FraRateioPrincipal.Caption = ""
    FraRateio.Caption = ""
    FraRateioBase.Caption = ""
    FraRateioNavega.Caption = ""
    FraRateioDados.Caption = ""
    FraRateioBase.BorderStyle = 0
    FraRateioNavega.BorderStyle = 0
    FraRateioDados.BorderStyle = 0
    FraRateioBotao.BorderStyle = 0
    '****************************************************************************************************************************
    DBGridRateio.Left = 100
    DBGridRateio.Top = 50
    DBGridRateio.Height = 1420
    DBGridRateio.Width = DBGridRateio.Width
    '****************************************************************************************************************************
    FraRateio.Left = 100
    FraRateio.Top = 150
    FraRateio.Height = 2800
    FraRateio.Width = 10300
    '****************************************************************************************************************************
    FraRateioBase.Left = 500
    FraRateioBase.Top = 120
    FraRateioBase.Height = 2100
    FraRateioBase.Width = 9600
    '****************************************************************************************************************************
    FraRateioNavega.Left = 0
    FraRateioNavega.Top = 0
    FraRateioNavega.Height = 1500
    FraRateioNavega.Width = DBGridRateio.Width + 100
    '****************************************************************************************************************************
    FraRateioDados.Left = 0
    FraRateioDados.Top = 1500
    FraRateioDados.Height = 500
    FraRateioDados.Width = DBGridRateio.Width + 100
    '****************************************************************************************************************************
    FraRateioBotao.Left = 1000
    FraRateioBotao.Top = 2300
    FraRateioBotao.Height = 400
    FraRateioBotao.Width = 950
    '****************************************************************************************************************************
    CmdRateioFirst.Left = 100
    CmdRateioFirst.Top = 500
    CmdRateioFirst.Height = 300
    CmdRateioFirst.Width = 300
    '****************************************************************************************************************************
    CmdRateioPrevious.Left = 100
    CmdRateioPrevious.Top = 800
    CmdRateioPrevious.Height = 300
    CmdRateioPrevious.Width = 300
    '****************************************************************************************************************************
    CmdRateioNext.Left = 100
    CmdRateioNext.Top = 1100
    CmdRateioNext.Height = 300
    CmdRateioNext.Width = 300
    '****************************************************************************************************************************
    CmdRateioLast.Left = 100
    CmdRateioLast.Top = 1400
    CmdRateioLast.Height = 300
    CmdRateioLast.Width = 300
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
End Sub
Private Sub ScrollRateio_Change()
    '********************************************* RATEIO ***********************************************************************
    FraRateioNavega.Left = -ScrollRateio.Value
    FraRateioDados.Left = -ScrollRateio.Value
End Sub
'*********************************************************************************************************************************
'************************************************** RATEIO ***********************************************************************
'*********************************************************************************************************************************
Private Sub CmdRateio_GotFocus(Index As Integer)
    ScrollRateio.Value = 0
    FraRateioNavega.Left = 0
End Sub
Private Sub CmdRateio_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub CmdRateio_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdRateio(Index).SetFocus
End Sub
Private Sub CmdRateio_Click(Index As Integer)
    If TxtGridRateio(0) = "" Then
        TxtGridRateio(0).SetFocus
        Exit Sub
    End If
    '********************************************* GRAVAR ***********************************************************************
    SQL = "DELETE ContRateioTmp " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "CCusto = " + AspTip + TxtGridRateio(0) + AspTip
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = "INSERT INTO ContRateioTmp (" + Chr(13)
        SQL = SQL + "Redutor" + ", " + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "CCusto" + ", " + Chr(13)
        SQL = SQL + "Rateio" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtRedutor) + ", " + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ", " + Chr(13)
        SQL = SQL + AspTip + TxtGridRateio(0) + AspTip + ", " + Chr(13)
        SQL = SQL + AspTip + MStr(TxtGridRateio(2)) + AspTip + ") " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    DisplayRateio
    '****************************************************************************************************************************
    For A = 0 To 2
        TxtGridRateio(A) = ""
    Next A
    TxtGridRateio(0).SetFocus
End Sub
Private Sub DisplayRateio()
    SQL = "SELECT " + Chr(13)
    SQL = SQL + " ContRateioTmp.CCusto As " + DBGridRateio.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadCCusto.Nome As " + DBGridRateio.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " ContRateioTmp.Rateio As " + DBGridRateio.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " ContRateioTmp" + " ," + Chr(13)
    SQL = SQL + " CadCCusto"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContRateioTmp.CCusto = CadCCusto.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY ContRateioTmp.CCusto"
    '****************************************************************************************************************************
    TblGridContRateio.Close
    TblGridContRateio.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridRateio.DataSource = TblGridContRateio
    If Not (TblGridContRateio.EOF) Then TblGridContRateio.MoveLast
    '****************************************************************************************************************************
    SQL = "SELECT SUM(Rateio) AS Total " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " ContRateioTmp" + " " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MascTip = "999#,###": MascCpo = MVal(TblCons("Total")): Mascara
    DBGridRateio.Columns(2).Caption = "% " + Trim(MascRet)
    Set TblCons = Nothing
End Sub
Private Sub CmdRateioFirst_Click()
    If Not (TblGridContRateio.EOF) Then TblGridContRateio.MoveFirst
    CmdRateioFirst.SetFocus
End Sub
Private Sub CmdRateioPrevious_Click()
    If Not TblGridContRateio.BOF Then TblGridContRateio.MovePrevious
    If DBGridRateio.Row < 0 Then TblGridContRateio.MoveFirst
    CmdRateioPrevious.SetFocus
End Sub
Private Sub CmdRateioNext_Click()
    If Not TblGridContRateio.EOF Then TblGridContRateio.MoveNext
    If DBGridRateio.Row < 0 Then TblGridContRateio.MoveLast
    CmdRateioNext.SetFocus
End Sub
Private Sub CmdRateioLast_Click()
    If Not (TblGridContRateio.EOF) Then TblGridContRateio.MoveLast
    CmdRateioLast.SetFocus
End Sub
Private Sub DBGridRateio_SelChange(Cancel As Integer)
    On Error Resume Next
    For A = 0 To 2
        TxtGridRateio(A) = DBGridRateio.Columns(A)
    Next A
End Sub
Private Sub TxtGridRateio_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtGridRateio(Index).SelStart = 0
    TxtGridRateio(Index).SelLength = Len(TxtGridRateio(Index))
    TxtGridRateio(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridRateio(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollRateio.Value = ScrollPosicao
    FraRateioNavega.Left = -ScrollRateio.Value
End Sub
Private Sub TxtGridRateio_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridRateio(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridRateio(Index)
            FrmGridCadCCusto.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGridRateio_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 2 Then
            CmdRateio(0).SetFocus
        Else
            If Index = 0 Then TxtGridRateio(2).SetFocus: Exit Sub
            Sendkeys "{TAB}"
        End If
        Exit Sub
    End If
    If Index = 0 Then
        If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
    End If
End Sub
Private Sub TxtGridRateio_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = "#####"                   'CCusto
    Masc(1) = ""                        'Nome
    Masc(2) = "99#.###"                 'Rateio
    TxtGridRateio(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridRateio(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridRateio(A) = ""
        Next A
        On Error Resume Next
        CmdOkEfetivar.SetFocus
        Exit Sub
    End If
    If Len(TxtGridRateio(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridRateio(Index): Mascara: TxtGridRateio(Index) = MascRet
        End If
        If Index = 0 Then
            MascCpo = TxtGridRateio(Index): Mascara: TxtGridRateio(Index) = MascRet
            SQL = "SELECT " + Chr(13)
            SQL = SQL + " ContRateioTmp.CCusto As " + DBGridRateio.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadCCusto.Nome As " + DBGridRateio.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " ContRateioTmp.Rateio As " + DBGridRateio.Columns(2).DataField + "  " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " ContRateioTmp" + " ," + Chr(13)
            SQL = SQL + " CadCCusto"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " ContRateioTmp.CCusto = CadCCusto.Codigo " + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " ContRateioTmp.Redutor = " + AspTip + TxtGridRateio(0) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridRateio(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridRateio(A): Mascara: TxtGridRateio(A) = MascRet
                        End If
                    Else
                        TxtGridRateio(A) = ""
                    End If
                Next A
                Set TblCons = Nothing
            End If
        End If
        If Index = 0 Then
            MascCpo = TxtGridRateio(Index): Mascara: TxtGridRateio(Index) = MascRet
            SQL = "SELECT * FROM CadCCusto " + Chr(13)
            SQL = SQL + "WHERE " + Chr(13)
            SQL = SQL + "Codigo = " + AspTip + TxtGridRateio(Index) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                MsgBox "Não Cadastrado", vbInformation, "Atenção"
                TxtGridRateio(Index).SetFocus
                Set TblCons = Nothing
                Exit Sub
            Else
                TxtGridRateio(Index + 1) = TblCons("Nome")
            End If
            Set TblCons = Nothing
        End If
        If Index = 2 Then
            '********************************************************************************************************************
            SQL = "SELECT SUM(Rateio) AS Total " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " ContRateioTmp" + " " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CCusto <> " + AspTip + TxtGridRateio(0) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Acumulado = TblCons("Total")
            Set TblCons = Nothing
            If MVal(TxtGridRateio(Index)) + Acumulado > 100 Then
                MsgBox "Percentual Invalido !!!", vbInformation, "Atenção"
                TxtGridRateio(Index).SetFocus
                Exit Sub
            End If
        End If
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    On Error Resume Next
    SQL = "DROP TABLE ContRateioTmp "
    AbreTabela.SqlSELECT (SQL)
End Sub
