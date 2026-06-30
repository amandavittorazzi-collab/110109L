VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCobDocChBaixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Baixa Automática de Documentos"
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
   Icon            =   "FrmCobDocChBaixa.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11245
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
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   7740
         Picture         =   "FrmCobDocChBaixa.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Sair"
         Top             =   5430
         Width           =   3500
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   120
         Picture         =   "FrmCobDocChBaixa.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Baixar"
         Top             =   5430
         Width           =   3500
      End
      Begin VB.CommandButton CmdVisualizar 
         Height          =   800
         Left            =   4020
         Picture         =   "FrmCobDocChBaixa.frx":0EDE
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Relatório"
         Top             =   5430
         Width           =   3500
      End
      Begin VB.TextBox TxtLibPrazo 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3375
         MaxLength       =   2
         TabIndex        =   9
         Top             =   2760
         Width           =   435
      End
      Begin VB.TextBox TxtLibVista 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3375
         MaxLength       =   2
         TabIndex        =   7
         Top             =   2340
         Width           =   435
      End
      Begin Threed.SSFrame FraCod 
         Height          =   735
         Left            =   240
         TabIndex        =   1
         Top             =   930
         Width           =   4365
         _Version        =   65536
         _ExtentX        =   7699
         _ExtentY        =   1296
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
         Begin VB.ComboBox TxtEspecie 
            Height          =   330
            Left            =   810
            Locked          =   -1  'True
            TabIndex        =   3
            Text            =   "CH"
            Top             =   270
            Width           =   705
         End
         Begin VB.TextBox TxtVencimento 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2970
            MaxLength       =   10
            TabIndex        =   5
            Top             =   240
            Width           =   1150
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Vencidos até :"
            Height          =   210
            Left            =   1830
            TabIndex        =   4
            Top             =   300
            Width           =   1050
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Espécie :"
            Height          =   210
            Left            =   90
            TabIndex        =   2
            Top             =   270
            Width           =   660
         End
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   0
         Top             =   5910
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
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1800
         Left            =   8340
         Picture         =   "FrmCobDocChBaixa.frx":11E8
         Stretch         =   -1  'True
         Top             =   1710
         Width           =   2550
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "CH"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   72
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   1650
         Left            =   5130
         TabIndex        =   13
         Top             =   1740
         Width           =   2070
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Dias para Liberação a Prazo :"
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
         Left            =   540
         TabIndex        =   8
         Top             =   2760
         Width           =   2340
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Dias para Liberação a Vista :"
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
         Left            =   540
         TabIndex        =   6
         Top             =   2340
         Width           =   2295
      End
   End
End
Attribute VB_Name = "FrmCobDocChBaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SqlWhere As String
Dim SQLOrdem As String
Private Sub Form_Load()
    ServerOk = "OK"
    On Error Resume Next
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtEspecie.Clear
    TxtEspecie.AddItem ("CH")
    TxtEspecie = "CH"
    TxtLibVista = "0"
    TxtLibPrazo = "0"
    TxtVencimento = CStr(TblWorkEmp("Data"))
    'Duplicados
End Sub
Private Sub TxtEspecie_GotFocus()
    If TxtEspecie = "" Then TxtEspecie = "CH"
    TxtEspecie.SelStart = 0
    TxtEspecie.SelLength = Len(TxtEspecie)
End Sub
Private Sub TxtEspecie_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("A") Or KeyAscii > Asc("Z") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEspecie_LostFocus()
    If TxtEspecie <> "" Then
        SQL = "SELECT * FROM  CobDocTipo "
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TxtEspecie)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
            MsgBox "Tipo de Documento Não Cadastrado ... ", vbExclamation, "Atenção !!!"
            TxtEspecie.SetFocus
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtVencimento_GotFocus()
    If TxtVencimento = "" Or Val(TxtVencimento) = 0 Then
        TxtVencimento = CStr(TblWorkEmp("Data"))
    End If
    TxtVencimento.SelStart = 0
    TxtVencimento.SelLength = Len(TxtVencimento)
    TxtVencimento.BackColor = &H80000016
End Sub
Private Sub TxtVencimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVencimento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVencimento_LostFocus()
    TxtVencimento.BackColor = &H80000005
    If Len(TxtVencimento) <> 0 Then
        Set Foco = FrmCobDoc.TxtVencimento
        MascTip = "##/##/####": MascCpo = TxtVencimento: Mascara: TxtVencimento = MascRet
        If CDate(TxtVencimento) > CDate(Date) Then
            MsgBox "VERIFIQUE DATA DO VENCIMENTO" + Chr(13) + Chr(13) + "SUPERIOR DA DATA DE HOJE...", vbCritical, "Atenção !!!"
            TxtVencimento.SetFocus
        End If
    End If
End Sub
Private Sub TxtLibVista_GotFocus()
    If TxtLibVista = "" Or Val(TxtLibVista) = 0 Then
        TxtLibVista = "0"
    End If
    TxtLibVista.SelStart = 0
    TxtLibVista.SelLength = Len(TxtLibVista)
    TxtLibVista.BackColor = &H80000016
End Sub
Private Sub TxtLibVista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLibVista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLibVista_LostFocus()
    TxtLibVista.BackColor = &H80000005
    If Len(TxtLibVista) <> 0 Then
        MascTip = "9#": MascCpo = TxtLibVista: Mascara: TxtLibVista = MascRet
    End If
End Sub
Private Sub TxtLibPrazo_GotFocus()
    If TxtLibPrazo = "" Or Val(TxtLibPrazo) = 0 Then
        TxtLibPrazo = "0"
    End If
    TxtLibPrazo.SelStart = 0
    TxtLibPrazo.SelLength = Len(TxtLibPrazo)
    TxtLibPrazo.BackColor = &H80000016
End Sub
Private Sub TxtLibPrazo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtLibPrazo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLibPrazo_LostFocus()
    TxtLibPrazo.BackColor = &H80000005
    If Len(TxtLibPrazo) <> 0 Then
        MascTip = "9#": MascCpo = TxtLibPrazo: Mascara: TxtLibPrazo = MascRet
    End If
End Sub
Private Sub CmdVisualizar_Click()
    If TxtVencimento = "" Then TxtVencimento.SetFocus: Exit Sub
    Screen.MousePointer = vbHourglass
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    Imprimir.ReportFileName = CaminhoRelatorio + "CobDocChBaixa.Rpt"
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    Imprimir.WindowTitle = "Relatório de Documentos a serem Baixados"
    Imprimir.SelectionFormula = ""
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.Especie} = " + Chr(34) + TxtEspecie + Chr(34)
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "IsNull({CobDoc.Pagamento})"
    '****************************************************************************************************************************
    DataVenc = "Date (" + Right(TxtVencimento, 4) + ", " + Mid(TxtVencimento, 4, 2) + ", " + Left(TxtVencimento, 2) + ") "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + " AND "
    Imprimir.SelectionFormula = Imprimir.SelectionFormula + "{CobDoc.VENCIMENTO} <= " + DataVenc
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    If TxtEspecie = "" Then
        TxtEspecie.SetFocus
        Exit Sub
    End If
    If TxtVencimento = "" Then
        TxtVencimento.SetFocus
        Exit Sub
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Baixando Matriz"
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = "UPDATE CobDoc SET " + Chr(13)
    SQL = SQL + " Alterado = " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + " , " + Chr(13)
    SQL = SQL + " Pagamento = Vencimento , " + Chr(13)
    SQL = SQL + " Liberacao  = Vencimento  + " + TxtLibVista + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Emissao >= Vencimento " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Especie = " + MSqlStr(TxtEspecie) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento <= " + MSqlDat(TxtVencimento) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " PagamentoFlag = " + MSqlStr("00000000")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    SQL = "UPDATE CobDoc SET " + Chr(13)
    SQL = SQL + " Alterado = " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + " , " + Chr(13)
    SQL = SQL + " Pagamento = Vencimento , " + Chr(13)
    SQL = SQL + " Liberacao  = Vencimento  + " + TxtLibPrazo + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Emissao < Vencimento " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Especie = " + MSqlStr(TxtEspecie) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Vencimento <= " + MSqlDat(TxtVencimento) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " PagamentoFlag = " + MSqlStr("00000000")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Duplicados()
    Screen.MousePointer = vbHourglass
    SQL = "SELECT * FROM CobDoc "
    MascTip = "##/##/####": MascCpo = "01/07/2002": Mascara
    SQL = SQL + " WHERE "
    SQL = SQL + "Emissao >= " + MascRetSql
    SQL = SQL + " AND "
    MascTip = "##/##/####": MascCpo = "31/07/2002": Mascara
    SQL = SQL + "Emissao <= " + MascRetSql
    SQL = SQL + " ORDER BY "
    SQL = SQL + " Documento , Especie , Banco , Agencia , Valor"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        MascTip = "########.##": MascCpo = TblCons("Valor"): Mascara
        Ac = TblCons("Documento") + TblCons("Especie") + TblCons("Banco") + TblCons("Agencia") + MascRet
        Me.Caption = Ac
        TblCons.MoveNext
        MascTip = "########.##": MascCpo = TblCons("Valor"): Mascara
        If Ac = TblCons("Documento") + TblCons("Especie") + TblCons("Banco") + TblCons("Agencia") + MascRet Then
            SQL = "DELETE CobDoc "
            SQL = SQL + "WHERE Registro = " + AspTip + TblCons("Registro") + AspTip
            AbreTabela.SqlSELECT (SQL)
        End If
    Wend
    Screen.MousePointer = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
