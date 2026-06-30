VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form FrmCafUfir 
   Caption         =   "Cadastro de Ufirs-Patrimônio"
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
   Icon            =   "FrmCafUfir.frx":0000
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
      Begin VB.Frame FraDuplicar 
         Caption         =   "DUPLICAR PARA DEMAIS EMPRESAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1365
         Left            =   6000
         TabIndex        =   7
         Top             =   1320
         Width           =   4425
         Begin VB.TextBox TxtEmprFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1500
            MaxLength       =   16
            TabIndex        =   11
            Top             =   840
            Width           =   420
         End
         Begin VB.TextBox TxtEmprIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1500
            MaxLength       =   16
            TabIndex        =   9
            Top             =   360
            Width           =   420
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa Final :"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   120
            TabIndex        =   10
            Top             =   870
            Width           =   1095
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "&Empresa Incial :"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   120
            TabIndex        =   8
            Top             =   390
            Width           =   1125
         End
         Begin VB.Image Image1 
            Height          =   735
            Left            =   3180
            Picture         =   "FrmCafUfir.frx":030A
            Stretch         =   -1  'True
            Top             =   330
            Width           =   855
         End
      End
      Begin VB.TextBox TxtMesAno 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2500
         MaxLength       =   7
         TabIndex        =   2
         Top             =   1590
         Width           =   840
      End
      Begin VB.TextBox TxtValor 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2500
         MaxLength       =   16
         TabIndex        =   4
         Top             =   1890
         Width           =   1920
      End
      Begin VB.TextBox TxtValorDepreciacao 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2500
         MaxLength       =   16
         TabIndex        =   6
         Top             =   2190
         Width           =   1920
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   5130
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
         TabIndex        =   13
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafUfir.frx":0614
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   14
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafUfir.frx":0D66
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   15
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
         TabIndex        =   16
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafUfir.frx":14B8
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   17
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafUfir.frx":1C0A
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   18
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCafUfir.frx":235C
      End
      Begin VB.OptionButton OptMesano 
         Caption         =   "Mes/Ano"
         Height          =   195
         Left            =   5535
         TabIndex        =   19
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptValor 
         Caption         =   "Valor"
         Height          =   195
         Left            =   7360
         TabIndex        =   20
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   30
         Top             =   5550
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10680
         Top             =   5370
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
               Picture         =   "FrmCafUfir.frx":28F6
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafUfir.frx":2C12
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafUfir.frx":2F2E
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafUfir.frx":324A
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafUfir.frx":3B26
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafUfir.frx":3E42
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafUfir.frx":4296
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafUfir.frx":46EA
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "MM/AAAA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   210
         Left            =   3500
         TabIndex        =   22
         Top             =   1620
         Width           =   825
      End
      Begin VB.Label LblMesano 
         AutoSize        =   -1  'True
         Caption         =   "&Mes/Ano :"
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
         Left            =   240
         TabIndex        =   1
         Top             =   1590
         Width           =   825
      End
      Begin VB.Label LblValor 
         AutoSize        =   -1  'True
         Caption         =   "&Valor/Fator :"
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
         Left            =   240
         TabIndex        =   3
         Top             =   1890
         Width           =   990
      End
      Begin VB.Label LblValordepreciacao 
         AutoSize        =   -1  'True
         Caption         =   "&Valor/Fator Depreciação :"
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
         Left            =   240
         TabIndex        =   5
         Top             =   2190
         Width           =   2040
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   21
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
            Object.Visible         =   0   'False
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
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
Attribute VB_Name = "FrmCafUfir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Opcao As String
Dim TblCafUfir As Recordset
Dim TblCafUfirAux As Recordset
Dim MesAno As String
Dim EmpresaBasica As String
Dim EmpresaBasicaIni As String
Dim EmpresaBasicaFin As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    EmpresaBasica = TblWorkEmp("Empresa")
    TxtEmprIni = "01"
    TxtEmprFin = "99"
    '****************************************************************************************************************************
    EmpresaBasicaIni = TxtEmprIni
    EmpresaBasicaFin = TxtEmprFin
    '****************************************************************************************************************************
    PopularTabelas
    '****************************************************************************************************************************
    Ativa_Botao
    '****************************************************************************************************************************
    FraDuplicar.Visible = False
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Ufirs-Patrimônio"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Ufirs-Patrimônio"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    FraDuplicar.Visible = False
    DoEvents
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
    OptMesano.Visible = False
    OptValor.Visible = False
    OptMesano.Value = False
    OptValor.Value = False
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
    TxtMesAno.Enabled = True
    TxtValor.Enabled = True
    TxtValorDepreciacao.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtMesAno.Enabled = False
    TxtValor.Enabled = False
    TxtValorDepreciacao.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = "SELECT * FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica) + "AND MesAno = " + AspTip + TblCafUfir("MesAno") + AspTip
    Set TblCafUfirAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCafUfirAux("MesAno"))) Then TxtMesAno = TblCafUfirAux("MesAno") Else TxtMesAno = ""
    If Not (IsNull(TblCafUfirAux("Valor"))) Then MascTip = "9999999999#,####": MascCpo = TblCafUfirAux("Valor"): Mascara: TxtValor = MascRet
    If Not (IsNull(TblCafUfirAux("ValorDepreciacao"))) Then MascTip = "9999999999#,####": MascCpo = TblCafUfirAux("ValorDepreciacao"): Mascara: TxtValorDepreciacao = MascRet
    MesAno = TxtMesAno
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    For A = MVal(TxtEmprIni) To MVal(TxtEmprFin)
        SQL = "SELECT Codigo FROM CadEmpresa WHERE Codigo = " + MSqlStr(MFormat(A, "##"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            SQL = "DELETE CafUfir " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(MFormat(A, "##")) + Chr(13)
            SQL = SQL + " AND   MesAno = " + MSqlStr(TxtMesAno)
            AbreTabela.SqlSELECT (SQL)
            '---------------------------------------------------------------------------------------------------------
            SQL = "INSERT INTO CafUfir (Empresa , MesAno , Valor , ValorDepreciacao) " + Chr(13)
            SQL = SQL + " Values (" + Chr(13)
            SQL = SQL + " " + MSqlStr(MFormat(A, "##")) + "," + Chr(13)
            SQL = SQL + " " + MSqlStr(TxtMesAno) + "," + Chr(13)
            SQL = SQL + " " + MSqlNum(TxtValor) + "," + Chr(13)
            SQL = SQL + " " + MSqlNum(TxtValorDepreciacao) + ")"
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    Screen.MousePointer = 0
End Sub
Private Sub PopularTabelas()
    '********************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '********************************************************************************************************************
    SQL = "SELECT Codigo FROM CadEmpresa ORDER BY Codigo"
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsEmp.EOF) Then
        TblConsEmp.MoveFirst
        While Not (TblConsEmp.EOF)
            SQL = " SELECT * FROM CafUfir" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
            SQL = SQL + " AND   MesAno IN(SELECT SubStr(MAX(SUBSTR(MesAno,4,4)||SUBSTR(MesAno,1,2)),5,2)||'/'||SubStr(MAX(SUBSTR(MesAno,4,4)||SUBSTR(MesAno,1,2)),1,4)" + Chr(13)
            SQL = SQL + "                 FROM   CafUfir" + Chr(13)
            SQL = SQL + "                 WHERE Empresa = " + MSqlStr(TblConsEmp("Codigo")) + Chr(13)
            SQL = SQL + "                 )"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            If Not (TblCons.EOF) Then
                MesAnoBase = TblCons("MesAno")
                Valor = TblCons("Valor")
                ValorDepreciacao = TblCons("ValorDepreciacao")
                '********************************************************************************************************************
                While Not (MDataInv(MesAnoBase) > "2021/12")
                    '****************************************************************************************************************
                    MesAnoBase = PFormat(MDataPrx(MesAnoBase), "##/20##")
                    '****************************************************************************************************************
                    SQL = "SELECT  Empresa FROM CafUfir WHERE Empresa = " + MSqlStr(TblConsEmp("Codigo")) + " AND MesAno = " + MSqlStr(MesAnoBase)
                    Set TblConsOk = AbreTabela.SqlSELECT(SQL)
                    If TblConsOk.EOF Then
                        SQL = "INSERT INTO CafUfir (Empresa , MesAno , Valor , ValorDepreciacao) " + Chr(13)
                        SQL = SQL + " Values (" + Chr(13)
                        SQL = SQL + " " + MSqlStr(TblConsEmp("Codigo")) + "," + Chr(13)
                        SQL = SQL + " " + MSqlStr(MesAnoBase) + "," + Chr(13)
                        SQL = SQL + " " + MSqlNum(Valor) + "," + Chr(13)
                        SQL = SQL + " " + MSqlNum(ValorDepreciacao) + ")"
                        AbreTabela.SqlSELECT (SQL)
                    End If
                    Set TblConsOk = Nothing
                Wend
            End If
            Set TblCons = Nothing
            TblConsEmp.MoveNext
        Wend
    End If
    Set TblConsEmp = Nothing
    '********************************************************************************************************************
    Screen.MousePointer = 0
    '********************************************************************************************************************
End Sub
Private Sub Limpa_Campos()
    TxtMesAno = ""
    TxtValor = ""
    TxtValorDepreciacao = ""
    FocoPoint = False
    TxtMesAno.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtMesAno = "" Then TxtMesAno.SetFocus: Exit Sub
    If TxtValor = "" Then TxtValor.SetFocus: Exit Sub
    If TxtValorDepreciacao = "" Then TxtValorDepreciacao.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    FraDuplicar.Visible = False
    If Button.Key = "CmdIncluir" Then
        FraDuplicar.Visible = True
        DoEvents
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtMesAno.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtMesAno.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        FraDuplicar.Visible = True
        DoEvents
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtMesAno.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtMesAno.SetFocus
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
        OptMesano.Value = True
        OptMesano.Visible = True
        OptValor.Visible = True
        Navega.Visible = True
        Screen.MousePointer = vbHourglass
        Navega.Min = 1
        SQL = "SELECT Count(*) FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not IsNull(TblCons(0)) Then
            Navega.Max = TblCons(0)
        Else
            Navega.Max = 1
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SQL = "SELECT MesAno FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica) + " ORDER BY MesAno"
        Set TblCafUfir = AbreTabela.SqlSELECT(SQL)
        TblCafUfir.MoveFirst
        Screen.MousePointer = 0
        Ler_Tabela
        Navega.Value = 0
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CafUfir.Rpt"
        Imprimir.WindowTitle = "Relatório de Cadastro de CafUfir"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCafUfir.Show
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
        If MesAno <> TxtMesAno Then
            SQL = "SELECT MesAno FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica) + " AND MesAno = " + AspTip + TxtMesAno + AspTip
            Set TblCafUfir = AbreTabela.SqlSELECT(SQL)
            If Not (TblCafUfir.EOF) Then
                MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
                TxtMesAno.SetFocus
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
    OptMesanoClick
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
    TxtMesAno.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
 On Error Resume Next
    TblCafUfir.MoveFirst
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
    If TblCafUfir.BOF Then Exit Sub
    TblCafUfir.MovePrevious
    If TblCafUfir.BOF Then Exit Sub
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
    If TblCafUfir.EOF Then Exit Sub
    TblCafUfir.MoveNext
    If TblCafUfir.EOF Then Exit Sub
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
    TblCafUfir.MoveLast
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
    Navega.SelStart = TblCafUfir.AbsolutePosition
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
     On Error Resume Next
    TblCafUfir.MoveFirst
    TblCafUfir.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptMesanoClick()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MesAno FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica) + " ORDER BY MesAno"
    Set TblCafUfir = AbreTabela.SqlSELECT(SQL)
    TblCafUfir.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptMesanoKeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptValor_Click()
    Screen.MousePointer = vbHourglass
    Navega.Min = 1
    SQL = "SELECT Count(*) FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not IsNull(TblCons(0)) Then
        Navega.Max = TblCons(0)
    Else
        Navega.Max = 1
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MesAno FROM CafUfir WHERE Empresa = " + MSqlStr(EmpresaBasica) + "  ORDER BY Valor"
    Set TblCafUfir = AbreTabela.SqlSELECT(SQL)
    TblCafUfir.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtMesAno_GotFocus()
    TxtMesAno.SelStart = 0
    TxtMesAno.SelLength = Len(TxtMesAno)
    TxtMesAno.BackColor = &H80000016
End Sub
Private Sub TxtMesAno_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistro = TxtClasse
        FocoPoint = True
        Set Foco = Me.TxtMesAno
        FrmGridCafUfir.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtMesAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMesAno_LostFocus()
    TxtMesAno.BackColor = &H80000005
    If TxtMesAno = "" Then Exit Sub
    If Len(TxtMesAno) <> 0 Then
        MascTip = "##/####": MascCpo = TxtMesAno: Mascara: TxtMesAno = MascRet
    End If
End Sub
Private Sub TxtMDataGotFocus()
    MensStatusBar "[F1]-Grid"
    TxtMesAno.SelStart = 0
    TxtMesAno.SelLength = Len(TxtMesAno)
    TxtMesAno.BackColor = &H80000016
End Sub
Private Sub TxtMDataKeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtMesAno = ""
        FocoPoint = True
        Set Foco = Me.TxtMesAno
        FrmGridCafUfir.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtMDataKeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtMDataLostFocus()
    TxtMesAno.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtMesAno = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtMesAno = "" Then Exit Sub
    MascTip = "##/####": MascCpo = TxtMesAno: Mascara: TxtMesAno = MascRet
    SQL = "SELECT MesAno FROM CafUfir  WHERE Empresa = " + MSqlStr(EmpresaBasica) + " AND MesAno = " + AspTip + TxtMesAno + AspTip
    Set TblCafUfir = AbreTabela.SqlSELECT(SQL)
    If Not (TblCafUfir.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbInformation, "Atenção ! ! !"
            Limpa_Campos
            TxtMesAno.SetFocus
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
            MsgBox "Não Cadastrado", vbInformation, "Atenção ! ! !"
            TxtMesAno.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtValor_GotFocus()
    TxtValor.SelStart = 0
    TxtValor.SelLength = Len(TxtValor)
    TxtValor.BackColor = &H80000016
End Sub
Private Sub TxtValor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValor_LostFocus()
    TxtValor.BackColor = &H80000005
    If Len(TxtValor) <> 0 Then
        MascTip = "9999999999#,####": MascCpo = TxtValor: Mascara: TxtValor = MascRet
    End If
End Sub
Private Sub TxtValorDepreciacao_GotFocus()
    TxtValorDepreciacao.SelStart = 0
    TxtValorDepreciacao.SelLength = Len(TxtValorDepreciacao)
    TxtValorDepreciacao.BackColor = &H80000016
End Sub
Private Sub TxtValorDepreciacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtValorDepreciacao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TxtEmprIni.SetFocus: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtValorDepreciacao_LostFocus()
    TxtValorDepreciacao.BackColor = &H80000005
    If Len(TxtValorDepreciacao) <> 0 Then
        MascTip = "9999999999#,####": MascCpo = TxtValorDepreciacao: Mascara: TxtValorDepreciacao = MascRet
    End If
End Sub
Private Sub TxtEmprIni_GotFocus()
    TxtEmprIni.SelStart = 0
    TxtEmprIni.SelLength = Len(TxtEmprIni)
    TxtEmprIni.BackColor = &H80000016
End Sub
Private Sub TxtEmprIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmprIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmprIni_LostFocus()
    TxtEmprIni.BackColor = &H80000005
    If TxtMesAno = "" Then Exit Sub
    If Len(TxtEmprIni) <> 0 Then
        MascTip = "##": MascCpo = TxtEmprIni: Mascara: TxtEmprIni = MascRet
    End If
End Sub
Private Sub TxtEmprFin_GotFocus()
    TxtEmprFin.SelStart = 0
    TxtEmprFin.SelLength = Len(TxtEmprFin)
    TxtEmprFin.BackColor = &H80000016
End Sub
Private Sub TxtEmprFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmprFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEmprFin_LostFocus()
    TxtEmprFin.BackColor = &H80000005
    If TxtMesAno = "" Then Exit Sub
    If Len(TxtEmprFin) <> 0 Then
        MascTip = "##": MascCpo = TxtEmprFin: Mascara: TxtEmprFin = MascRet
        If MVal(TxtEmprFin) < MVal(TxtEmprIni) Then TxtEmprIni.SetFocus
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub

