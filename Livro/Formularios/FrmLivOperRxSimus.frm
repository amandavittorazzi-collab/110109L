VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivOperRxSimus 
   Caption         =   "Importações de Lançamentos Fiscais-Simus"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11475
   Icon            =   "FrmLivOperRxSimus.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame SSFrame1 
      Height          =   6285
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11086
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
      Begin VB.CommandButton CmdLog 
         Appearance      =   0  'Flat
         Caption         =   "&Log"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   4200
         Picture         =   "FrmLivOperRxSimus.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   3570
         Width           =   3500
      End
      Begin VB.CommandButton CmdOK 
         Appearance      =   0  'Flat
         Caption         =   "&Importar"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   4200
         Picture         =   "FrmLivOperRxSimus.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   4380
         Width           =   3500
      End
      Begin VB.CommandButton CmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "&Sair"
         Height          =   800
         Left            =   4200
         Picture         =   "FrmLivOperRxSimus.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   5190
         Width           =   3500
      End
      Begin VB.CheckBox ChkListaChave 
         Caption         =   "Check1"
         Height          =   225
         Left            =   7850
         TabIndex        =   16
         Top             =   220
         Width           =   165
      End
      Begin VB.CheckBox ChkLista 
         Caption         =   "Check1"
         Height          =   225
         Left            =   120
         TabIndex        =   1
         Top             =   220
         Width           =   165
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   800
         Left            =   4200
         TabIndex        =   8
         Top             =   2460
         Width           =   3500
         _Version        =   65536
         _ExtentX        =   6174
         _ExtentY        =   1411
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
         Alignment       =   2
         Begin VB.TextBox TxtDataFin 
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
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   2100
            MaxLength       =   10
            TabIndex        =   12
            Top             =   240
            Width           =   1150
         End
         Begin VB.TextBox TxtDataIni 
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
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   750
            MaxLength       =   10
            TabIndex        =   10
            Top             =   240
            Width           =   1150
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   225
            TabIndex        =   9
            Top             =   300
            Width           =   465
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "à"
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
            Left            =   1950
            TabIndex        =   11
            Top             =   300
            Width           =   90
         End
      End
      Begin VB.ListBox ListaChave 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5520
         Left            =   7800
         MultiSelect     =   2  'Extended
         TabIndex        =   18
         Top             =   550
         Width           =   3500
      End
      Begin VB.Frame FraRegistro 
         Height          =   800
         Left            =   4200
         TabIndex        =   5
         Top             =   1140
         Width           =   3500
         Begin VB.CheckBox ChkLimpar 
            Caption         =   "Limpar e Carregar Novamente"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   255
            Left            =   200
            TabIndex        =   7
            Top             =   480
            Width           =   3000
         End
         Begin VB.CheckBox ChkRegistro 
            Caption         =   "Carregar por Chave Registro"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   255
            Left            =   200
            TabIndex        =   6
            Top             =   180
            Width           =   3000
         End
      End
      Begin VB.ListBox Lista 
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
         Height          =   5415
         Left            =   60
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   550
         Width           =   4035
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   405
         Left            =   4230
         Top             =   2010
         Visible         =   0   'False
         Width           =   3465
         _ExtentX        =   6112
         _ExtentY        =   714
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   65280
         Picture         =   "FrmLivOperRxSimus.frx":1D68
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "REGISTROS"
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
         Height          =   315
         Left            =   7800
         TabIndex        =   17
         Top             =   200
         Width           =   3500
      End
      Begin VB.Label LblLista 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "PROCESSOS"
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
         Height          =   315
         Left            =   90
         TabIndex        =   2
         Top             =   200
         Width           =   4005
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Importações de Lançamentos Fiscais-Superus"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   4200
         TabIndex        =   4
         Top             =   200
         Width           =   3500
      End
   End
End
Attribute VB_Name = "FrmLivOperRxSimus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Cod As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    CarregaLista
    '****************************************************************************************************************************
    TxtDataIni = MDataPri(TblWorkEmp("Data"))
    TxtDataFin = MDataUlt(TblWorkEmp("Data"))
    '****************************************************************************************************************************
End Sub
Private Sub CarregaLista()
    Lista.Clear
    Lista.AddItem ("01-CEPS")
    Lista.AddItem ("02-FORNECEDORES")
    Lista.AddItem ("03-DESTINATÁRIOS")
    Lista.AddItem ("04-PRODUTOS")
    Lista.AddItem ("05-EQUIPAMENTOS ECF/PDV")
    Lista.AddItem ("06-OPERADORAS DE CARTÃO")
    '---------------------------------------------------------------
    Lista.AddItem ("51-COMPRAS E ENTRADAS DIVS  (GEMS)")
    Lista.AddItem ("52-VENDAS E FATURAMENTO   (PEDIDOS)")
    Lista.AddItem ("53-VENDAS E FATURAMENTO   (ECFS)")
    Lista.AddItem ("54-OUTRAS ENTRADAS/SAIDAS (MIP)")
    Lista.AddItem ("55-CARTÕES (DÉBITO/CRÉDITO) (CCC)")
    Lista.AddItem ("56-INVENTÁRIO (ESTOQUE) (LIVESTINV")
End Sub
Private Sub ChkLista_Click()
    If ChkLista.Value = 0 Then
       For A = 0 To Lista.ListCount - 1
           Lista.Selected(A) = False
       Next A
    End If
    If ChkLista.Value = 1 Then
       For A = 0 To Lista.ListCount - 1
           Lista.Selected(A) = True
       Next A
    End If
    Lista.ListIndex = 0
    Lista.TopIndex = 0
End Sub
Private Sub Lista_Click()
    ChkRegistro.Enabled = False
    ListaChave.Clear
    CmdOK.Enabled = False
    ChkReg = 0
    For A = 0 To Lista.ListCount - 1
        Cd = Left(Lista.List(A), 2)
        If Cd = "51" Or Cd = "52" Or Cd = "53" Then
           If Lista.Selected(A) = True Then
              ChkRegistro.Enabled = True
              ChkReg = ChkReg + 1
           End If
        End If
        If Lista.Selected(A) = True Then CmdOK.Enabled = True
    Next A
    If ChkReg > 1 Then ChkRegistro.Enabled = False
End Sub
Private Sub ChkRegistro_Click()
    If ChkRegistro.Value = 1 Then
        Cod = ""
        For A = 0 To Lista.ListCount - 1
            Cd = Left(Lista.List(A), 2)
            If Cd = "51" And Lista.Selected(A) = True Then Lista.Selected(A + 1) = False: Lista.Selected(A + 2) = False: Lista.ListIndex = A: Cod = Cd
            If Cd = "52" And Lista.Selected(A) = True Then Lista.Selected(A - 1) = False: Lista.Selected(A + 1) = False: Lista.ListIndex = A: Cod = Cd
            If Cd = "53" And Lista.Selected(A) = True Then Lista.Selected(A - 2) = False: Lista.Selected(A - 1) = False: Lista.ListIndex = A: Cod = Cd
            If Not (Cd = "51" Or Cd = "52" Or Cd = "53") Then Lista.Selected(A) = False
        Next A
        If Cod <> "" Then CarregaListaChave
    Else
        Ac = 0
        For A = 0 To Lista.ListCount - 1
            If Ac = 0 And Lista.Selected(A) = True Then
               Ac = 1
            Else
               Lista.Selected(A) = False
            End If
        Next A
        Lista.ListIndex = 0
    End If
End Sub
Private Sub ChkListaChave_Click()
    If ChkListaChave.Value = 0 Then
       For A = 0 To ListaChave.ListCount - 1
           ListaChave.Selected(A) = False
       Next A
    End If
    If ChkListaChave.Value = 1 Then
       For A = 0 To ListaChave.ListCount - 1
           ListaChave.Selected(A) = True
       Next A
    End If
    ListaChave.ListIndex = 0
    ListaChave.TopIndex = 0
End Sub
Private Sub CarregaListaChave()
    If Cod = "51" Then
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        ListaChave.Clear
        '****************************************************************************************************************************
        SQL = " SELECT Data,ChaveRegistro,NumDoc||'-'||SerieDoc AS Documento FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS" + Link + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + " AND   (ValorTotal > " + MSqlNum(0) + " OR SituaDocFiscal = " + MSqlNum(6) + ")" + Chr(13)
        SQL = SQL + " ORDER BY Data,ChaveRegistro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaChave.AddItem (PFormat(TblCons("ChaveRegistro"), "##########") + "   " + Format(TblCons("Data"), "DD/MM/YYYY") + "   " + TblCons("Documento"))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    '********************************************************************************************************************************
    '********************************************************************************************************************************
    '********************************************************************************************************************************
    If Cod = "52" Then
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        ListaChave.Clear
        '****************************************************************************************************************************
        SQL = " SELECT Data,ChaveRegistro,NumeroNota||'-'||Serie AS Documento FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + " ORDER BY Data,ChaveRegistro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaChave.AddItem (PFormat(TblCons("ChaveRegistro"), "##########") + "   " + Format(TblCons("Data"), "DD/MM/YYYY") + "   " + TblCons("Documento"))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Screen.MousePointer = 0
    End If
    '********************************************************************************************************************************
    '********************************************************************************************************************************
    '********************************************************************************************************************************
    If Cod = "53" Then
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        ListaChave.Clear
        '****************************************************************************************************************************
        SQL = " SELECT Data,ChaveRegistro,TO_CHAR(NumeracaoInicial,'000000')||'-'||Ecf AS Documento FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF" + Link + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + " ORDER BY Data,ChaveRegistro"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaChave.AddItem (PFormat(TblCons("ChaveRegistro"), "##########") + "   " + Format(TblCons("Data"), "DD/MM/YYYY") + "   " + TblCons("Documento"))
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Screen.MousePointer = 0
    End If

End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
End Sub
Private Sub TxtDataIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        If Format(TxtDataIni, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataIni = DataIni: TxtDataIni.SetFocus
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
End Sub
Private Sub TxtDataFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        If Format(TxtDataFin, "MMYYYY") <> Format(TblWorkEmp("Data"), "MMYYYY") Then TxtDataFin = DataFin: TxtDataFin.SetFocus
        If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
           TxtDataIni.SetFocus
        End If
    End If
End Sub
Private Sub CmdLog_Click()
    Screen.MousePointer = vbHourglass
    '---------------------------------------------------------------
    Open "C:\Linner\Video.Txt" For Output As #1
    SQL = "SELECT * FROM LivOperRxSimusLog ORDER BY Modulo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Print #1, MLeftSt("MODULO", 30);
        Print #1, MLeftSt("DESCRICAO", 60);
        Print #1, MLeftSt("OCORRENCIA", 512)
        While Not (TblCons.EOF)
            Print #1, MLeftSt(TblCons("Modulo"), 30);
            Print #1, MLeftSt(TblCons("Descricao"), 60);
            Print #1, MLeftSt(TblCons("Ocorrencia"), 512)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Close
    RetVal = Shell("Notepad.Exe C:\Linner\Video.TXT", vbMaximizedFocus)
    '---------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub CmdOk_Click()
    Screen.MousePointer = vbHourglass
    ErrNoStop = True
    CmdLog.Enabled = False
    CmdOK.Enabled = False
    CmdCancel.Enabled = False
    '---------------------------------------------------------------
    For A = 0 To Lista.ListCount - 1
        If Lista.Selected(A) = True Then
            Cd = Left(Lista.List(A), 2)
            If Cd = "01" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Ceps": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'CEPS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "CEPS"
                Ceps
            End If
            If Cd = "02" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Fornecedores": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'FORNECEDORES'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "FORNECEDORES"
                Fornecedores
            End If
            If Cd = "03" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Destinatarios": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'DESTINATARIOS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "DESTINATARIOS"
                Destinatarios
            End If
            If Cd = "04" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Produtos": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'PRODUTOS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "PRODUTOS"
                Produtos
            End If
            If Cd = "05" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Pdvs": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'PDVS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "PDVS"
                Pdvs
            End If
            If Cd = "06" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Operadoras": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'OPERADORAS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "OPERADORAS"
                Operadoras
            End If
            If Cd = "51" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Gems": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'GEMS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "GEMS"
                Gems
            End If
            If Cd = "52" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Pedidos": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'PEDIDOS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "PEDIDOS"
                Pedidos
            End If
            If Cd = "53" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Ecfs": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'ECFS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "ECFS"
                Ecfs
            End If
            If Cd = "54" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Mips": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'MIPS'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "MIPS"
                Mips
            End If
            If Cd = "55" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Cartao": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'CARTAO'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "CARTAO"
                Cartao
            End If
            If Cd = "56" Then
                '******************************************************************************************************************************************
                LblMsn = "Limpando Log de Inventario": DoEvents
                '******************************************************************************************************************************************
                SQL = " DELETE  LivOperRxSimusLog" + Chr(13)
                SQL = SQL + " WHERE Modulo = 'INVENTARIO'"
                AbreTabela.SqlSELECT (SQL)
                '******************************************************************************************************************************************
                ErrModule = "INVENTARIO"
                Inventario
            End If
        End If
    Next A
    '---------------------------------------------------------------
    CmdLog.Enabled = True
    CmdOK.Enabled = True
    CmdCancel.Enabled = True
    ChkRegistro.Value = 0
    ChkLimpar.Value = 0
    ListaChave.Clear
    Termometro.Visible = False
    ErrNoStop = False
    LblMsn = "Importações de Lançamentos Fiscais-Simus": DoEvents
    For A = 0 To Lista.ListCount - 1
        Lista.Selected(A) = False
    Next A
    ChkLista.Value = 0
    Screen.MousePointer = 0
End Sub
Private Sub Ceps()
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = 100
    Termometro.Visible = True
    '******************************************************************************************************************************************
    LblMsn = "Incluindo Log do Cep": DoEvents
    Termometro.Value = 35
    '******************************************************************************************************************************************
    SQL = " INSERT INTO LivOperRxSimusLog " + Chr(13)
    SQL = SQL + " SELECT 'CEPS',CODIGO||' '||SUBSTR(NOME||RPAD(' ',50),1,50)||' '||CEP||' '||SUBSTR(CIDADE||RPAD(' ',50),1,50)||ESTADO,'CEP INVALIDO'" + Chr(13)
    SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    SQL = SQL + " WHERE (CEP,CIDADE,ESTADO) " + Chr(13)
    SQL = SQL + " IN    ( " + Chr(13)
    SQL = SQL + "        SELECT CEP,CIDADE,ESTADO " + Chr(13)
    SQL = SQL + "        FROM " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    SQL = SQL + "        GROUP BY CEP,CIDADE,ESTADO " + Chr(13)
    SQL = SQL + "        MINUS" + Chr(13)
    SQL = SQL + "        (SELECT Codigo,Nome,UF" + Chr(13)
    SQL = SQL + "        FROM    Cep" + Chr(13)
    SQL = SQL + "        UNION ALL" + Chr(13)
    SQL = SQL + "        SELECT Codigo,Nome,UF" + Chr(13)
    SQL = SQL + "        FROM   CepPadrao)" + Chr(13)
    SQL = SQL + "        )" + Chr(13)
    SQL = SQL + " AND    Codigo IN (SELECT Fornecedor FROM " + CaminhoSistemaTerceiros + ".VI_SL_Entradas" + Link + Chr(13)
    SQL = SQL + "                   WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT DEstIno FROM " + CaminhoSistemaTerceiros + ".VI_SL_VendasPedido" + Link + Chr(13)
    SQL = SQL + "                   WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************************************
    Call SqlLdrExist
    Call SqlLdrCtl(CaminhoOracle, "Cep", "C:\LINNER\ControlCep.Txt", 1, False)
    '******************************************************************************************************************************************
    LblMsn = "Selecionando Novos Ceps": DoEvents
    Termometro.Value = 80
    '******************************************************************************************************************************************
    SQL = " (" + Chr(13)
    SQL = SQL + "  SELECT CEP AS Codigo,CIDADE AS Nome,Estado AS UF,'1058' AS Pais FROM  " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    SQL = SQL + "  WHERE Codigo IN (SELECT Fornecedor FROM " + CaminhoSistemaTerceiros + ".VI_SL_Entradas" + Link + Chr(13)
    SQL = SQL + "                   WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Destino FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VendasPedido" + Link + Chr(13)
    SQL = SQL + "                   WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + "  MINUS" + Chr(13)
    SQL = SQL + "  (" + Chr(13)
    SQL = SQL + "   SELECT CEP,CIDADE,ESTADO,'1058' FROM  " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    SQL = SQL + "   WHERE (CEP,CIDADE,ESTADO) " + Chr(13)
    SQL = SQL + "   IN ( " + Chr(13)
    SQL = SQL + "       SELECT CEP,CIDADE,ESTADO " + Chr(13)
    SQL = SQL + "       FROM  " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    SQL = SQL + "       GROUP BY CEP,CIDADE,ESTADO " + Chr(13)
    SQL = SQL + "       MINUS" + Chr(13)
    SQL = SQL + "       (" + Chr(13)
    SQL = SQL + "        SELECT Codigo,Nome,UF" + Chr(13)
    SQL = SQL + "        FROM Cep" + Chr(13)
    SQL = SQL + "        UNION ALL" + Chr(13)
    SQL = SQL + "        SELECT Codigo,Nome,UF" + Chr(13)
    SQL = SQL + "        FROM CepPadrao" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    SQL = SQL + "   AND   Codigo IN (" + Chr(13)
    SQL = SQL + "                    SELECT Fornecedor FROM " + CaminhoSistemaTerceiros + ".VI_SL_Entradas" + Link + Chr(13)
    SQL = SQL + "                    WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                    UNION" + Chr(13)
    SQL = SQL + "                    SELECT Destino FROM  " + CaminhoSistemaTerceiros + ".VI_SL_VendasPedido" + Link + Chr(13)
    SQL = SQL + "                    WHERE Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    SQL = SQL + "  )" + Chr(13)
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + " MINUS" + Chr(13)
    SQL = SQL + " SELECT Codigo,Nome,UF,Pais FROM Cep"
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCep.EOF) Then
        TblConsCep.MoveFirst
        While Not (TblConsCep.EOF)
            '**********************************************************
            SqlLdrTxt = MSqlStr(TblConsCep("Codigo")) + ";"            'CODIGO
            SqlLdrTxt = SqlLdrTxt + MSqlStr(TblConsCep("Nome")) + ";"  'NOME
            SqlLdrTxt = SqlLdrTxt + MSqlStr("") + ";"                  'ENDERECO
            SqlLdrTxt = SqlLdrTxt + MSqlStr("") + ";"                  'BAIRRO
            SqlLdrTxt = SqlLdrTxt + MSqlStr(TblConsCep("UF")) + ";"    'UF
            SqlLdrTxt = SqlLdrTxt + MSqlStr(TblConsCep("Pais")) + ";"  'PAIS
            SqlLdrTxt = Replace(SqlLdrTxt, "'", "")
            Print #1, SqlLdrTxt
            '**********************************************************
            TblConsCep.MoveNext
        Wend
    End If
    Set TblConsCep = Nothing
    Close
    LblMsn = "Incluindo Novos Ceps": DoEvents
    Termometro.Value = 100
    '******************************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\ControlCep.Txt")
    Termometro.Visible = False
    '******************************************************************************************************************************************
    LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
End Sub
Private Sub Fornecedores()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsn = "Selecionando Novos Fornecedores": DoEvents
    '********************************************************************************************************************
    SQL = " SELECT CODIGO," + Chr(13)
    SQL = SQL + " REFERENCIA," + Chr(13)
    SQL = SQL + " ATIVO," + Chr(13)
    SQL = SQL + " TIPO," + Chr(13)
    SQL = SQL + " TIPOPAGAMENTO," + Chr(13)
    SQL = SQL + " FISJUR," + Chr(13)
    SQL = SQL + " CNPJCPF," + Chr(13)
    SQL = SQL + " IERG," + Chr(13)
    SQL = SQL + " RAZAO," + Chr(13)
    SQL = SQL + " NOME," + Chr(13)
    SQL = SQL + " ENDERECO," + Chr(13)
    SQL = SQL + " NUMERO," + Chr(13)
    SQL = SQL + " BAIRRO," + Chr(13)
    SQL = SQL + " CEP," + Chr(13)
    SQL = SQL + " CREDITOICMS," + Chr(13)
    SQL = SQL + " CREDITOIPI," + Chr(13)
    SQL = SQL + " CREDITOPIS," + Chr(13)
    SQL = SQL + " CREDITOCOFINS," + Chr(13)
    SQL = SQL + " CREDITOBASECOFINS," + Chr(13)
    SQL = SQL + " CREDITOBASECOFINS" + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " MINUS" + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " SELECT P.Codigo," + Chr(13)
    SQL = SQL + " P.Pessoas," + Chr(13)
    SQL = SQL + " F.Ativo," + Chr(13)
    SQL = SQL + " F.Tipo," + Chr(13)
    SQL = SQL + " F.TipoPagamento," + Chr(13)
    SQL = SQL + " F.FiSJur," + Chr(13)
    SQL = SQL + " F.CnpjCpf," + Chr(13)
    SQL = SQL + " F.IeRg," + Chr(13)
    SQL = SQL + " F.Razao," + Chr(13)
    SQL = SQL + " F.Nome," + Chr(13)
    SQL = SQL + " F.Endereco," + Chr(13)
    SQL = SQL + " F.Numero," + Chr(13)
    SQL = SQL + " F.Bairro," + Chr(13)
    SQL = SQL + " F.Cep," + Chr(13)
    SQL = SQL + " F.CredItoIcms," + Chr(13)
    SQL = SQL + " F.CredItoIpi," + Chr(13)
    SQL = SQL + " F.CreditoPis," + Chr(13)
    SQL = SQL + " F.CreditoCofins," + Chr(13)
    SQL = SQL + " F.CredItoBaseCofins," + Chr(13)
    SQL = SQL + " F.CredItoBasePis" + Chr(13)
    SQL = SQL + " FROM  CadFornecedor F,CodPessoas P,Cep C" + Chr(13)
    SQL = SQL + " WHERE F.Codigo = P.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Tipo   = 'FOR'" + Chr(13)
    SQL = SQL + " AND   F.Cep    = C.Codigo" + Chr(13)
    '******************************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '******************************************************************************************************************************************
    Set TblConsFor = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsFor.EOF) Then
        TblConsFor.MoveFirst
        While Not (TblConsFor.EOF)
            SQL = " SELECT Codigo,Pessoas FROM CodPessoas" + Chr(13)
            SQL = SQL + " WHERE Tipo = " + MSqlStr("FOR") + Chr(13)
            SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsFor("Referencia")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                '*************************************************************************************************************
                LblMsn = "Ajustando Fornecedor:" + TblConsFor("Codigo"): DoEvents
                Termometro.Value = Termometro.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CadFornecedor SET" + Chr(13)
                SQL = SQL + " Ativo = " + MSqlStr(TblConsFor("Ativo")) + "," + Chr(13)
                SQL = SQL + " Tipo = " + MSqlStr(TblConsFor("Tipo")) + "," + Chr(13)
                SQL = SQL + " TipoPagamento = " + MSqlStr(TblConsFor("TipoPagamento")) + "," + Chr(13)
                SQL = SQL + " FiSJur = " + MSqlStr(TblConsFor("FiSJur")) + "," + Chr(13)
                SQL = SQL + " CnpjCpf = " + MSqlStr(TblConsFor("CnpjCpf")) + "," + Chr(13)
                SQL = SQL + " IeRg = " + MSqlStr(TblConsFor("IeRg")) + "," + Chr(13)
                SQL = SQL + " Razao = " + MSqlStr(TblConsFor("Razao")) + "," + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsFor("Nome")) + "," + Chr(13)
                SQL = SQL + " Endereco = " + MSqlStr(TblConsFor("Endereco")) + "," + Chr(13)
                SQL = SQL + " Numero = " + MSqlStr(TblConsFor("Numero")) + "," + Chr(13)
                SQL = SQL + " Bairro = " + MSqlStr(TblConsFor("Bairro")) + "," + Chr(13)
                SQL = SQL + " Cep = " + MSqlStr(TblConsFor("Cep")) + "," + Chr(13)
                SQL = SQL + " CredItoIcms = " + MSqlStr(TblConsFor("CredItoIcms")) + "," + Chr(13)
                SQL = SQL + " CredItoIpi = " + MSqlStr(TblConsFor("CredItoIpi")) + "," + Chr(13)
                SQL = SQL + " CreditoPis = " + MSqlStr(TblConsFor("CreditoPis")) + "," + Chr(13)
                SQL = SQL + " CreditoCofins = " + MSqlStr(TblConsFor("CreditoCofins")) + "," + Chr(13)
                SQL = SQL + " CredItoBaseCofins = " + MSqlNum(TblConsFor("CredItoBaseCofins")) + "," + Chr(13)
                SQL = SQL + " CredItoBasePis = " + MSqlNum(TblConsFor("CredItoBasePis")) + " " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsFor("Codigo"))
                AbreTabela.SqlSELECT (SQL)
           Else
                If TblConsFor("Referencia") <= 999999 Then
                    CodigoOk = TblConsFor("Codigo")
                Else
                    SQL = " SELECT MIN(Codigo) AS Codigo " + Chr(13)
                    SQL = SQL + " FROM CodPessoas" + Chr(13)
                    SQL = SQL + " WHERE Pessoas = " + MSqlNum(0) + Chr(13)
                    SQL = SQL + " AND   Tipo = " + MSqlStr("FOR")
                    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                    CodigoOk = TblConsVinc("Codigo")
                    Set TblConsVinc = Nothing
                End If
                '*************************************************************************************************************
                LblMsn = "Incluindo Fornecedor:" + CodigoOk: DoEvents
                '*************************************************************************************************************
                SQL = "UPDATE CodPessoas SET" + Chr(13)
                SQL = SQL + " Pessoas = " + MSqlNum(TblConsFor("Referencia")) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(CodigoOk)
                SQL = SQL + " AND Tipo = " + MSqlStr("FOR") + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                SQL = "DELETE CadFornecedor" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(CodigoOk)
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                SQL = " INSERT INTO CadFornecedor (" + Chr(13)
                SQL = SQL + " Codigo," + Chr(13)
                SQL = SQL + " Ativo," + Chr(13)
                SQL = SQL + " Tipo," + Chr(13)
                SQL = SQL + " TipoPagamento," + Chr(13)
                SQL = SQL + " FiSJur," + Chr(13)
                SQL = SQL + " CnpjCpf," + Chr(13)
                SQL = SQL + " IeRg," + Chr(13)
                SQL = SQL + " Razao," + Chr(13)
                SQL = SQL + " Nome," + Chr(13)
                SQL = SQL + " Endereco," + Chr(13)
                SQL = SQL + " Numero," + Chr(13)
                SQL = SQL + " Bairro," + Chr(13)
                SQL = SQL + " Cep," + Chr(13)
                SQL = SQL + " CredItoIcms," + Chr(13)
                SQL = SQL + " CredItoIpi," + Chr(13)
                SQL = SQL + " CreditoPis," + Chr(13)
                SQL = SQL + " CreditoCofins," + Chr(13)
                SQL = SQL + " CredItoBaseCofins," + Chr(13)
                SQL = SQL + " CredItoBasePis)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(CodigoOk) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("Ativo")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("Tipo")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("TipoPagamento")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("FiSJur")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("CnpjCpf")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("IeRg")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("Razao")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Left(TblConsFor("Nome"), 30)) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("Endereco")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("Numero")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("Bairro")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("Cep")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("CredItoIcms")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("CredItoIpi")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("CreditoPis")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsFor("CreditoCofins")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsFor("CredItoBaseCofins")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsFor("CredItoBasePis")) + ")"
                AbreTabela.SqlSELECT (SQL)
            End If
            TblConsFor.MoveNext
        Wend
    End If
    Set TblConsFor = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Termometro.Visible = False
    LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
End Sub
Private Sub Destinatarios()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsn = "Selecionando Novos Destinatarios": DoEvents
    '********************************************************************************************************************
    SQL = " SELECT CODIGO," + Chr(13)
    SQL = SQL + " REFERENCIA," + Chr(13)
    SQL = SQL + " ATIVO," + Chr(13)
    SQL = SQL + " TIPO," + Chr(13)
    SQL = SQL + " FISJUR," + Chr(13)
    SQL = SQL + " CNPJCPF," + Chr(13)
    SQL = SQL + " IERG," + Chr(13)
    SQL = SQL + " RAZAO AS NomeFat," + Chr(13)
    SQL = SQL + " NOME," + Chr(13)
    SQL = SQL + " ENDERECO," + Chr(13)
    SQL = SQL + " NUMERO," + Chr(13)
    SQL = SQL + " BAIRRO," + Chr(13)
    SQL = SQL + " CEP" + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " MINUS" + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " SELECT P.Codigo," + Chr(13)
    SQL = SQL + " P.Pessoas," + Chr(13)
    SQL = SQL + " F.Ativo," + Chr(13)
    SQL = SQL + " F.Tipo," + Chr(13)
    SQL = SQL + " F.FiSJur," + Chr(13)
    SQL = SQL + " F.CnpjCpf," + Chr(13)
    SQL = SQL + " F.IeRg," + Chr(13)
    SQL = SQL + " F.NomeFat," + Chr(13)
    SQL = SQL + " F.Nome," + Chr(13)
    SQL = SQL + " F.Endereco," + Chr(13)
    SQL = SQL + " F.Numero," + Chr(13)
    SQL = SQL + " F.Bairro," + Chr(13)
    SQL = SQL + " F.Cep" + Chr(13)
    SQL = SQL + " FROM  CadDestinatario F,CodPessoas P,Cep C" + Chr(13)
    SQL = SQL + " WHERE F.Codigo = P.Codigo" + Chr(13)
    SQL = SQL + " AND   P.Tipo   = 'DES'" + Chr(13)
    SQL = SQL + " AND   F.Cep    = C.Codigo" + Chr(13)
    '******************************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '******************************************************************************************************************************************
    Set TblConsDes = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsDes.EOF) Then
        TblConsDes.MoveFirst
        While Not (TblConsDes.EOF)
            SQL = " SELECT Codigo,Pessoas FROM CodPessoas" + Chr(13)
            SQL = SQL + " WHERE Tipo = " + MSqlStr("FOR") + Chr(13)
            SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsDes("Referencia")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                '*************************************************************************************************************
                LblMsn = "Ajustando Destinatario:" + TblConsDes("Codigo"): DoEvents
                Termometro.Value = Termometro.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CadDestinatario SET" + Chr(13)
                SQL = SQL + " Ativo = " + MSqlStr(TblConsDes("Ativo")) + "," + Chr(13)
                SQL = SQL + " Tipo = " + MSqlStr(TblConsDes("Tipo")) + "," + Chr(13)
                SQL = SQL + " FiSJur = " + MSqlStr(TblConsDes("FiSJur")) + "," + Chr(13)
                SQL = SQL + " CnpjCpf = " + MSqlStr(TblConsDes("CnpjCpf")) + "," + Chr(13)
                SQL = SQL + " IeRg = " + MSqlStr(TblConsDes("IeRg")) + "," + Chr(13)
                SQL = SQL + " NomeFat = " + MSqlStr(TblConsDes("NomeFat")) + "," + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(Left(TblConsDes("Nome"), 28)) + "," + Chr(13)
                SQL = SQL + " Endereco = " + MSqlStr(TblConsDes("Endereco")) + "," + Chr(13)
                SQL = SQL + " Numero = " + MSqlStr(TblConsDes("Numero")) + "," + Chr(13)
                SQL = SQL + " Bairro = " + MSqlStr(TblConsDes("Bairro")) + "," + Chr(13)
                SQL = SQL + " Cep = " + MSqlStr(TblConsDes("Cep")) + " " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsDes("Codigo"))
                AbreTabela.SqlSELECT (SQL)
           Else
                If TblConsDes("Referencia") <= 999999 Then
                    CodigoOk = TblConsDes("Codigo")
                Else
                    SQL = " SELECT MIN(Codigo) AS Codigo " + Chr(13)
                    SQL = SQL + " FROM CodPessoas" + Chr(13)
                    SQL = SQL + " WHERE Pessoas = " + MSqlNum(0) + Chr(13)
                    SQL = SQL + " AND   Tipo = " + MSqlStr("FOR")
                    Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                    CodigoOk = TblConsVinc("Codigo")
                    Set TblConsVinc = Nothing
                End If
                '*************************************************************************************************************
                LblMsn = "Incluindo Destinatario:" + CodigoOk: DoEvents
                '*************************************************************************************************************
                SQL = "UPDATE CodPessoas SET" + Chr(13)
                SQL = SQL + " Pessoas = " + MSqlNum(TblConsDes("Referencia")) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(CodigoOk)
                SQL = SQL + " AND Tipo = " + MSqlStr("DES") + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                SQL = "DELETE CadDestinatario" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(CodigoOk)
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                SQL = " INSERT INTO CadDestinatario (" + Chr(13)
                SQL = SQL + " Codigo," + Chr(13)
                SQL = SQL + " Ativo," + Chr(13)
                SQL = SQL + " Tipo," + Chr(13)
                SQL = SQL + " FiSJur," + Chr(13)
                SQL = SQL + " CnpjCpf," + Chr(13)
                SQL = SQL + " IeRg," + Chr(13)
                SQL = SQL + " NomeFat," + Chr(13)
                SQL = SQL + " Nome," + Chr(13)
                SQL = SQL + " Endereco," + Chr(13)
                SQL = SQL + " Numero," + Chr(13)
                SQL = SQL + " Bairro," + Chr(13)
                SQL = SQL + " Cep)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(CodigoOk) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("Ativo")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("Tipo")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("FiSJur")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("CnpjCpf")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("IeRg")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("NomeFat")) + "," + Chr(13)
                SQL = SQL + MSqlStr(Left(TblConsDes("Nome"), 28)) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("Endereco")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("Numero")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("Bairro")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsDes("Cep")) + ")"
                AbreTabela.SqlSELECT (SQL)
            End If
            TblConsDes.MoveNext
        Wend
    End If
    Set TblConsDes = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Termometro.Visible = False
    LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
End Sub
Private Sub Produtos()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsn = "Selecionando Novos Produtos": DoEvents
    '********************************************************************************************************************
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " TRIM(REPLACE(TO_CHAR(V.Codigo / 10 , '99999999900000.0'),'.','-')) AS Codigo," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(V.Codigo)) AS Referencia," + Chr(13)
    SQL = SQL + " TRIM(SUBSTR(TRIM(V.Nome),1,40)) AS Nome," + Chr(13)
    SQL = SQL + " NVL(E.Embalagem,'Un') AS Unidade," + Chr(13)
    SQL = SQL + " DECODE(NVL(G.PisTrib,'1'),'0','2',NVL(G.PisTrib,'1')) AS CreditoPis," + Chr(13)
    SQL = SQL + " L.Pis AS CreditoPisPEr," + Chr(13)
    SQL = SQL + " DECODE(NVL(G.CofinsTrIb,'1'),'0','2',NVL(G.CofinsTrIb,'1')) AS CreditoCofins," + Chr(13)
    SQL = SQL + " L.Cofins AS CreditoCofinsPEr," + Chr(13)
    SQL = SQL + " G.TabelaCodigo AS NaTRec," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(V.Grupo,'00000')) AS Grupo," + Chr(13)
    SQL = SQL + " A.Codigo AS DEparTamEnTo," + Chr(13)
    SQL = SQL + " '0000' AS Decreto," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(A.CST,'000'),'000')) AS Situacao," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(A.CST,'000'),'000')) AS SituacaoFe," + Chr(13)
    SQL = SQL + " NVL(A.Aliquota,0) AS SintegraIcm," + Chr(13)
    SQL = SQL + " NVL(A.Reducao,0) AS SintegraReducao," + Chr(13)
    SQL = SQL + " NVL(I.Ipi,0) AS SintegraIpi," + Chr(13)
    SQL = SQL + " SUBSTR(REPLACE(TRIM(TO_CHAR(To_Number(NVL(REPLACE(C.Nome,'.',''),0)),'00000000')),'#','0'),1,8) AS Dip," + Chr(13)
    SQL = SQL + " SUBSTR(TRIM(TO_CHAR(E.CodBarra,'00000000000000')),2) AS Ean," + Chr(13)
    SQL = SQL + " TRIM(TO_CHAR(NVL(I.TipoItem,'00'),'00')) AS Setor" + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Produtos" + Link + " V," + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Produtos_Ean" + Link + " E," + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Produtos_Tipos" + Link + " T," + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Produtos_Impostos" + Link + " I," + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Classificacao" + Link + " C," + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Aliquota" + Link + " A," + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Loja" + Link + " L," + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".Produtos_Tipos_Vigencia" + Link + " G" + Chr(13)
    SQL = SQL + " WHERE E.Codigo = I.Codigo" + Chr(13)
    SQL = SQL + " AND   V.Codigo  = I.Codigo" + Chr(13)
    SQL = SQL + " AND   A.Codigo  = I.Icms" + Chr(13)
    SQL = SQL + " AND   L.Codigo  = I.Loja" + Chr(13)
    SQL = SQL + " AND   C.Codigo(+) = I.Classificacao" + Chr(13)
    SQL = SQL + " AND   V.TipoProduto = T.Codigo" + Chr(13)
    SQL = SQL + " AND   L.NumeroLoja(+) = 1" + Chr(13)
    SQL = SQL + " AND   E.VendaPadrao = 'S'" + Chr(13)
    SQL = SQL + " AND  G.CodigoProdutosTipos = T.Codigo" + Chr(13)
    SQL = SQL + " AND  G.InicioVigencia = (SELECT MAX(H.InicioVigencia)" + Chr(13)
    SQL = SQL + "                          FROM  " + CaminhoSistemaTerceiros + ".Produtos_Tipos_Vigencia" + Link + " H" + Chr(13)
    SQL = SQL + "                          WHERE H.CodigoProdutosTipos = G.CodigoProdutosTipos" + Chr(13)
    SQL = SQL + "                          AND H.InicioVigencia <= " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + "                          )"
    '********************************************************************************************************************
    SQL = SQL + " MINUS" + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Codigo," + Chr(13)
    SQL = SQL + " Referencia," + Chr(13)
    SQL = SQL + " Nome," + Chr(13)
    SQL = SQL + " Unidade," + Chr(13)
    SQL = SQL + " CreditoPis," + Chr(13)
    SQL = SQL + " CreditoPisPer ," + Chr(13)
    SQL = SQL + " CreditoCofins ," + Chr(13)
    SQL = SQL + " CreditoCofinsPer," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " Grupo," + Chr(13)
    SQL = SQL + " Departamento," + Chr(13)
    SQL = SQL + " Decreto," + Chr(13)
    SQL = SQL + " Situacao," + Chr(13)
    SQL = SQL + " SituacaoFe," + Chr(13)
    SQL = SQL + " SintegraIcm," + Chr(13)
    SQL = SQL + " SintegraReducao," + Chr(13)
    SQL = SQL + " SintegraIpi," + Chr(13)
    SQL = SQL + " Dip," + Chr(13)
    SQL = SQL + " Ean ," + Chr(13)
    SQL = SQL + " Setor" + Chr(13)
    SQL = SQL + " FROM CadProduto"
    '******************************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '******************************************************************************************************************************************
    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsPro.EOF) Then
        TblConsPro.MoveFirst
        While Not (TblConsPro.EOF)
            SQL = " SELECT Codigo FROM CadProduto" + Chr(13)
            SQL = SQL + " WHERE Referencia = " + MSqlStr(TblConsPro("Referencia")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                '*************************************************************************************************************
                LblMsn = "Ajustando Produto         " + TblConsPro("Codigo"): DoEvents
                Termometro.Value = Termometro.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CadProduto SET" + Chr(13)
                SQL = SQL + " Referencia = " + MSqlStr(TblConsPro("Referencia")) + "," + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsPro("Nome")) + "," + Chr(13)
                SQL = SQL + " Unidade = " + MSqlStr(TblConsPro("Unidade")) + "," + Chr(13)
                SQL = SQL + " CreditoPis = " + MSqlStr(TblConsPro("CreditoPis")) + "," + Chr(13)
                SQL = SQL + " CreditoPisPer = " + MSqlNum(TblConsPro("CreditoPisPer")) + "," + Chr(13)
                SQL = SQL + " CreditoCofins = " + MSqlStr(TblConsPro("CreditoCofins")) + "," + Chr(13)
                SQL = SQL + " CreditoCofinsPer = " + MSqlNum(TblConsPro("CreditoCofinsPer")) + "," + Chr(13)
                SQL = SQL + " NatRec = " + MSqlStr(TblConsPro("NatRec")) + "," + Chr(13)
                SQL = SQL + " Grupo = " + MSqlStr(TblConsPro("Grupo")) + "," + Chr(13)
                SQL = SQL + " Departamento = " + MSqlStr(TblConsPro("Departamento")) + "," + Chr(13)
                SQL = SQL + " Decreto = " + MSqlStr(TblConsPro("Decreto")) + "," + Chr(13)
                SQL = SQL + " Situacao = " + MSqlStr(TblConsPro("Situacao")) + "," + Chr(13)
                SQL = SQL + " SituacaoFe = " + MSqlStr(TblConsPro("SituacaoFe")) + "," + Chr(13)
                SQL = SQL + " SintegraIcm = " + MSqlNum(TblConsPro("SintegraIcm")) + "," + Chr(13)
                SQL = SQL + " SintegraReducao = " + MSqlNum(TblConsPro("SintegraReducao")) + "," + Chr(13)
                SQL = SQL + " SintegraIpi = " + MSqlNum(TblConsPro("SintegraIpi")) + "," + Chr(13)
                SQL = SQL + " Dip = " + MSqlStr(TblConsPro("Dip")) + "," + Chr(13)
                SQL = SQL + " Ean = " + MSqlStr(TblConsPro("Ean")) + "," + Chr(13)
                SQL = SQL + " Setor = " + MSqlStr(TblConsPro("Setor")) + " " + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsPro("Codigo"))
                AbreTabela.SqlSELECT (SQL)
           Else
                If TblConsPro("Referencia") <= 999999 Then
                    CodigoOk = TblConsPro("Codigo")
                Else
                    For A = 1 To 999999
                        CodigoOk = PFormat(A, "#####-#")
                        SQL = " SELECT Codigo AS Codigo " + Chr(13)
                        SQL = SQL + " FROM CadProduto"
                        SQL = SQL + " WHERE Codigo = " + MSqlStr(CodigoOk)
                        Set TblConsVinc = AbreTabela.SqlSELECT(SQL)
                        If TblConsVinc.EOF Then Exit For
                    Next A
                    Set TblConsVinc = Nothing
                End If
                '*************************************************************************************************************
                LblMsn = "Incluindo Produtos         " + TblConsPro("Codigo"): DoEvents
                '*************************************************************************************************************
                SQL = "DELETE CadProdutos" + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(CodigoOk)
                AbreTabela.SqlSELECT (SQL)
                '*************************************************************************************************************
                SQL = " INSERT INTO CadProdutos (" + Chr(13)
                SQL = SQL + " Codigo ," + Chr(13)
                SQL = SQL + " Referencia ," + Chr(13)
                SQL = SQL + " Nome ," + Chr(13)
                SQL = SQL + " Unidade ," + Chr(13)
                SQL = SQL + " CreditoPis ," + Chr(13)
                SQL = SQL + " CreditoPisPer ," + Chr(13)
                SQL = SQL + " CreditoCofins ," + Chr(13)
                SQL = SQL + " CreditoCofinsPer ," + Chr(13)
                SQL = SQL + " NatRec ," + Chr(13)
                SQL = SQL + " Grupo ," + Chr(13)
                SQL = SQL + " Departamento ," + Chr(13)
                SQL = SQL + " Decreto ," + Chr(13)
                SQL = SQL + " Situacao ," + Chr(13)
                SQL = SQL + " SituacaoFe ," + Chr(13)
                SQL = SQL + " SintegraIcm ," + Chr(13)
                SQL = SQL + " SintegraReducao ," + Chr(13)
                SQL = SQL + " SintegraIpi ," + Chr(13)
                SQL = SQL + " Dip ," + Chr(13)
                SQL = SQL + " Ean ," + Chr(13)
                SQL = SQL + " Setor )" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(CodigoOk) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Referencia")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Nome")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Unidade")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("CreditoPis")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsPro("CreditoPisPer")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("CreditoCofins")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsPro("CreditoCofinsPer")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("NatRec")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Grupo")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Departamento")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Decreto")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Situacao")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("SituacaoFe")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsPro("SintegraIcm")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsPro("SintegraReducao")) + "," + Chr(13)
                SQL = SQL + MSqlNum(TblConsPro("SintegraIpi")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Dip")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Ean")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsPro("Setor")) + "," + Chr(13)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblConsPro.MoveNext
        Wend
    End If
    Set TblConsPro = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Termometro.Visible = False
    LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
End Sub
Private Sub Pdvs()
        Screen.MousePointer = vbHourglass
        '****************************************************************************************************************************
        LblMsn = "Selecionando Equipamentos Ecf/Pdv": DoEvents
        '****************************************************************************************************************************
        SQL = " SELECT"
        SQL = SQL + " DISTINCT P.ModeloEquipamento AS Fabricante," + Chr(13)
        SQL = SQL + " P.ModeloEquipamento AS Modelo," + Chr(13)
        SQL = SQL + " '01/01/2000' AS Aquisicao," + Chr(13)
        SQL = SQL + " P.NumeroSerie AS Serial," + Chr(13)
        SQL = SQL + " P.Pdv AS Ecf," + Chr(13)
        SQL = SQL + " L.NumeroLoja AS Empresa" + Chr(13)
        SQL = SQL + " FROM  Lojas_Pdv P" + "," + Chr(13)
        SQL = SQL + " Loja L" + "," + Chr(13)
        SQL = SQL + " MapaResumo M" + Chr(13)
        SQL = SQL + " WHERE P.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Pdv=P.Pdv" + Chr(13)
        SQL = SQL + " AND   M.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + " ORDER BY L.NumeroLoja,P.Pdv"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        '****************************************************************************************************************************
        LblMsn = " Ajustando Cadastros de LivEcfs": DoEvents
        '****************************************************************************************************************************
        SQL = " SELECT"
        SQL = SQL + " DISTINCT P.ModeloEquipamento AS Fabricante," + Chr(13)
        SQL = SQL + " P.ModeloEquipamento AS Modelo," + Chr(13)
        SQL = SQL + " '01/01/2000' AS Aquisicao," + Chr(13)
        SQL = SQL + " P.NumeroSerie AS Serial," + Chr(13)
        SQL = SQL + " P.Pdv AS Ecf," + Chr(13)
        SQL = SQL + " L.NumeroLoja AS Empresa" + Chr(13)
        SQL = SQL + " FROM  Lojas_Pdv P" + "," + Chr(13)
        SQL = SQL + " Loja L" + "," + Chr(13)
        SQL = SQL + " MapaResumo M" + Chr(13)
        SQL = SQL + " WHERE P.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " AND   M.Pdv=P.Pdv" + Chr(13)
        SQL = SQL + " AND   M.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + " ORDER BY L.NumeroLoja,P.Pdv"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                SQL = " SELECT Ecf, Empresa, Serial, Fabricante, Aquisicao, Modelo" + Chr(13)
                SQL = SQL + " FROM  LivEcf" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(PFormat(TblCons("Empresa"), "##")) + Chr(13)
                SQL = SQL + " AND   Ecf = " + MSqlStr(PFormat(TblCons("Ecf"), "###"))
                Set TblConsEcf = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsEcf.EOF) Then
                    SQL = " UPDATE LivEcf SET" + Chr(13)
                    SQL = SQL + " Serial = " + MSqlStr(TblCons("Serial")) + "," + Chr(13)
                    SQL = SQL + " Fabricante = " + MSqlStr(TblCons("Fabricante")) + "," + Chr(13)
                    SQL = SQL + " Aquisicao = " + MSqlDat(TblCons("Aquisicao")) + "," + Chr(13)
                    SQL = SQL + " Modelo = " + MSqlStr(TblCons("Modelo")) + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(PFormat(TblCons("Empresa"), "##")) + Chr(13)
                    SQL = SQL + " AND   Ecf = " + MSqlStr(PFormat(TblCons("Ecf"), "###"))
                    AbreTabela.SqlSELECT (SQL)
                Else
                    SQL = " INSERT INTO LivEcf (Ecf, Empresa, Serial, Fabricante, Aquisicao, Modelo) VALUES " + Chr(13)
                    SQL = SQL + "(" + Chr(13)
                    SQL = SQL + MSqlStr(PFormat(TblCons("Ecf"), "###")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(PFormat(TblCons("Empresa"), "##")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Serial")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Fabricante")) + "," + Chr(13)
                    SQL = SQL + MSqlDat(TblCons("Aquisicao")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Modelo")) + Chr(13)
                    SQL = SQL + ")"
                    AbreTabela.SqlSELECT (SQL)
                End If
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        Screen.MousePointer = 0
        LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
End Sub
Private Sub Operadoras()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblMsn = "Selecionando Novos Fornecedores": DoEvents
    '********************************************************************************************************************
    SQL = " SELECT SUBSTR(TRIM(TO_CHAR(REFERENCIA , '9000000')),3,4) AS Codigo," + Chr(13)
    SQL = SQL + " CODIGO AS Fornecedor," + Chr(13)
    SQL = SQL + " REFERENCIA," + Chr(13)
    SQL = SQL + " TRIM(NVL(SUBSTR(Razao,1,20),'SEM NOME')) AS Nome" + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " " + CaminhoSistemaTerceiros + ".VI_SL_PESSOAS" + Link + Chr(13)
    SQL = SQL + " WHERE Codigo IN (SELECT DISTINCT Codigo FROM " + CaminhoSistemaTerceiros + ".VI_SL_Administradora" + Link + ")" + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " MINUS" + Chr(13)
    '********************************************************************************************************************
    SQL = SQL + " SELECT F.Codigo," + Chr(13)
    SQL = SQL + " F.Nome," + Chr(13)
    SQL = SQL + " F.Fornecedor," + Chr(13)
    SQL = SQL + " F.Referencia" + Chr(13)
    SQL = SQL + " FROM  CCCOperadora F" + Chr(13)
    '******************************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '******************************************************************************************************************************************
    Set TblConsOpe = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsOpe.EOF) Then
        TblConsOpe.MoveFirst
        While Not (TblConsOpe.EOF)
            SQL = " SELECT Codigo FROM CCCOperadora" + Chr(13)
            SQL = SQL + " WHERE Codigo = " + MSqlNum(TblConsOpe("Codigo")) + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                '*************************************************************************************************************
                LblMsn = "Ajustando Operadora:" + TblConsOpe("Codigo"): DoEvents
                Termometro.Value = Termometro.Value + 1
                '*************************************************************************************************************
                SQL = " UPDATE CCCOperadora SET" + Chr(13)
                SQL = SQL + " Nome = " + MSqlStr(TblConsOpe("Nome")) + "," + Chr(13)
                SQL = SQL + " Fornecedor = " + MSqlStr(TblConsOpe("Fornecedor")) + "," + Chr(13)
                SQL = SQL + " Referencia = " + MSqlStr(TblConsOpe("Referencia")) + Chr(13)
                SQL = SQL + " WHERE Codigo = " + MSqlStr(TblConsOpe("Codigo"))
                AbreTabela.SqlSELECT (SQL)
           Else
                 '*************************************************************************************************************
                LblMsn = "Incluindo Operadora:" + CodigoOk: DoEvents
                '*************************************************************************************************************
                SQL = " INSERT INTO CCCOperadora (" + Chr(13)
                SQL = SQL + " Codigo," + Chr(13)
                SQL = SQL + " Nome," + Chr(13)
                SQL = SQL + " Status," + Chr(13)
                SQL = SQL + " Banco," + Chr(13)
                SQL = SQL + " Empresas," + Chr(13)
                SQL = SQL + " Fornecedor," + Chr(13)
                SQL = SQL + " Referencia," + Chr(13)
                SQL = SQL + " DC)" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(TblConsOpe("Codigo")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsOpe("Nome")) + "," + Chr(13)
                SQL = SQL + MSqlStr("00") + "," + Chr(13)
                SQL = SQL + MSqlStr("000") + "," + Chr(13)
                SQL = SQL + MSqlStr("X") + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsOpe("Fornecedor")) + "," + Chr(13)
                SQL = SQL + MSqlStr(TblConsOpe("Referencia")) + "," + Chr(13)
                SQL = SQL + MSqlStr("C") + ")"
                AbreTabela.SqlSELECT (SQL)
            End If
            TblConsOpe.MoveNext
        Wend
    End If
    Set TblConsOpe = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    Termometro.Visible = False
    LblMsn = "Importações de Lançamentos Fiscais-Superus": DoEvents
End Sub
Private Sub Gems()
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Sistema = "Gems"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or PLstCount(ListaChave) <> 0 Then
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "Sistema") + Chr(13)
        End If
        SQL = SQL + "                   )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "Sistema") + Chr(13)
        End If
        SQL = SQL + "                   )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsPagar " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "Sistema") + Chr(13)
        End If
        SQL = SQL + "                   )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsAplicacao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "Sistema") + Chr(13)
        End If
        SQL = SQL + "                   )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('1','2')" + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "Sistema") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        SQL = SQL + " AND   TipoGems IN ('1','2')" + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "Sistema") + Chr(13)
        End If
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_Entradas" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   (ValorTotal > " + MSqlNum(0) + " OR SituaDocFiscal = " + MSqlNum(6) + ")" + Chr(13)
    If PLstCount(ListaChave) <> 0 Then
        SQL = SQL + PLstSel("A", ListaChave, 10, "L", True, "ChaveRegistro") + Chr(13)
    End If
    SQL = SQL + " AND   (TipoNotaMov,TipoNota,ChaveRegistro)" + Chr(13)
    SQL = SQL + "                                          NOT IN (" + Chr(13)
    SQL = SQL + "                                                  SELECT SUBSTR(RegFiscal,1,1) AS TipoNotaMov," + Chr(13)
    SQL = SQL + "                                                         SUBSTR(RegFiscal,2,1) AS TipoNota," + Chr(13)
    SQL = SQL + "                                                         SUBSTR(RegFiscal,3) AS ChaveRegistro " + Chr(13)
    SQL = SQL + "                                                  FROM  EstGems " + Chr(13)
    SQL = SQL + "                                                  WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                                  AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                                  AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                                                 )" + Chr(13)
    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    EmpCod = PFormat(TblConsEstgems("Empresa"), "##")
            '****************************************************************************************************************************
'            If LogLivro = False Then
'                If RegistroPadrao = True Then
'                   SQL = " SELECT Registro " + Chr(13)
'                   SQL = SQL + " FROM ( " + Chr(13)
'                   SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
'                   SQL = SQL + "  MINUS" + Chr(13)
'                   SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
'                   SQL = SQL + "  )" + Chr(13)
'                   SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
'                   Set TblEstGems = AbreTabela.SqlSELECT(SQL)
'                   Registro = TblEstGems("Registro")
'                   Set TblEstGems = Nothing
'                Else
'                    SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
'                    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
'                    Set TblCons = AbreTabela.SqlSELECT(SQL)
'                    If IsNull(TblCons("Registro")) Then
'                        Registro = EmpCod + "000001"
'                    Else
'                        Registro = CStr(Val(TblCons("Registro")) + 1)
'                    End If
'                    Set TblCons = Nothing
'                End If
'            Else
                SQL = " SELECT " + UsuarioOracle + ".EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpCod + PFormat(TblEstGems("Reg"), "##############")
                Set TblEstGems = Nothing
'            End If
              '************************************************************************************************************************
                Registro = PFormat(Registro, "################")
                '************************************************************************************************************************
     '************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsEstgems.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "################")
        '************************************************************************************************************************
        '*********************************************** SPED *******************************************************************
        '************************************************************************************************************************
        Importacao = MNull(TblConsEstgems("CodDocImp"))
        ImportacaoNumero = MNull(TblConsEstgems("NumDocImp"))
        IndPgto = MNull(TblConsEstgems("Ind_Pagto"))
        ChaveNfe = MNull(TblConsEstgems("NumeroNotaE"))
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        Data = TblConsEstgems("Data")
        Prazo = "0"
        Empresa = PFormat(TblConsEstgems("Empresa"), "##")
        '************************************************************************************************************************
        CfopTrOk = False
        CfopTr = Right(TblConsEstgems("Cfop"), 3)
        '************************************************************************************************************************
        If CfopTr = "151" Then CfopTrOk = True
        If CfopTr = "152" Then CfopTrOk = True
        If CfopTr = "153" Then CfopTrOk = True
        If CfopTr = "154" Then CfopTrOk = True
        If CfopTr = "408" Then CfopTrOk = True
        If CfopTr = "409" Then CfopTrOk = True
        If CfopTr = "552" Then CfopTrOk = True
        If CfopTr = "557" Then CfopTrOk = True
        '************************************************************************************************************************
        If CfopTrOk = False Then
            TipoGems = "1"
            EmpresaEntrada = PFormat(TblConsEstgems("Empresa"), "##")
            EmpresaSaida = ""
        Else
            TipoGems = "2"
            EmpresaEntrada = PFormat(TblConsEstgems("Empresa"), "##")
            '********************************************************************************************************************
            SQL = " SELECT E.Codigo FROM CadEmpresa E,CadFornecedor F, CodPessoas P " + Chr(13)
            SQL = SQL + " WHERE E.Cnpj = F.CnpjCpf" + Chr(13)
            SQL = SQL + " AND   E.Codigo <> '00'" + Chr(13)
            SQL = SQL + " AND   P.Codigo = F.Codigo" + Chr(13)
            SQL = SQL + " AND   P.Pessoas = " + MSqlStr(TblConsEstgems("Fornecedor"))
            SQL = SQL + " AND   P.Tipo = " + MSqlStr("FOR") + Chr(13)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Me.Hide
                MsgBox "NÃO CADASTRADO FORNECEDOR " + Chr(13) + Chr(13) + "     CÓDIGO : " + CStr(TblConsEstgems("Fornecedor")) + " COMO LOJA" + Chr(13) + Chr(13) + "CFOP TRANSFERENCIA : " + TblConsEstgems("Cfop") + Chr(13) + Chr(13) + "    CHAVE REGISTRO:" + CStr(TblConsEstgems("ChaveRegistro")) + Chr(13) + Chr(13) + " DOCUMENTO:" + TblConsEstgems("NumDoc") + " " + Format(TblConsEstgems("Data"), "DD/MM/YY"), vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                GoTo 1000
            End If
            '********************************************************************************************************************
            EmpresaSaida = TblCons(0)
            Set TblCons = Nothing
        End If
        '************************************************************************************************************************
        Locais = "00000"
        Pedido = ""
        ConferidoOk = "X"
        UsuarioCadastro = UsuarioOracle
        EtiquetaOk = "X"
        EstoqueOk = "X"
        EstoqueFiscalOk = ""
        PagarOk = "X"
        ReceberOk = "X"
        '************************************************************************************************************************
        '********************************************* CONTABIL 2 ***************************************************************
        '************************************************************************************************************************
        Documento = PFormat(TblConsEstgems("NumDoc"), "999######")
        DocumentoSerie = MNull(TblConsEstgems("SerieDoc"))
        DocumentoEspecie = MNull(TblConsEstgems("EspecieDoc")): If DocumentoEspecie = "" Then DocumentoEspecie = "NF"
        If TblConsEstgems("CodModFiscal") = "55" Then
            DocumentoEspecie = "FE"
        End If
        DocumentoData = TblConsEstgems("DataEmissao")
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
        SQL = SQL + " WHERE Tipo = " + MSqlStr("FOR") + Chr(13)
        SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsEstgems("Fornecedor")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        DocumentoEmitente = TblCons("Codigo")
        '****************************************************************************************************************************
        SQL = " SELECT CnpjCpf FROM CadFornecedor" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(DocumentoEmitente)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            DocumentoCnpjCpf = TblCons("CnpjCpf")
        Else
            DocumentoCnpjCpf = 0
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        TipoMovimento = PFormat(TblConsEstgems("TipoMovimentacao"), "###")
        TipoMovimentoPg = TipoMovimento
        CF = "0000000"
        Cfop = PFormat(TblConsEstgems("Cfop"), "{####}")
        Ipi = MVal(TblConsEstgems("ValorIpi"))
        Icms = MVal(TblConsEstgems("ValorIcms"))
        IcmsDevido = MVal(TblConsEstgems("ValorIcmsDevido"))
        '****************************************************************************************************************************
        SQL = " SELECT SUM(ICMSST_REL) FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_FISCAIS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   TipoNotaMov =  " + MSqlStr(TblConsEstgems("TipoNotaMov"))
        SQL = SQL + " AND   TipoNota =  " + MSqlStr(TblConsEstgems("TipoNota"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        IcmsSt = TblCons(0)
        Set TblCons = Nothing
        '****************************************************************************************************************************
        SegFrete = MVal(TblConsEstgems("ValorSeguro")) + MVal(TblConsEstgems("ValorFrete"))
        DespAces = 0
        DespDiversas = MVal(TblConsEstgems("DespesasAcessoriasValor"))
        Desconto = MVal(TblConsEstgems("Desconto"))
        DescontoProduto = 0
        PautaFiscal = MVal(TblConsEstgems("ValorPautaFiscal"))
        AReceber = 0
        BaseIpi = MVal(TblConsEstgems("BaseIpi"))
        BaseIcms = MVal(TblConsEstgems("BaseIcms"))
        ValorContabil = MVal(TblConsEstgems("ValorTotal"))
        ValorTotal = MVal(TblConsEstgems("ValorTotal"))
        SituaDocFiscal = ""
        If Not IsNull(TblConsEstgems("SituaDocFiscal")) Then
            If MVal(TblConsEstgems("SituaDocFiscal")) = 6 Then
                SituaDocFiscal = " COMPLEMENTAR"
            End If
        End If
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + TblConsEstgems("TipoNotaMov") + TblConsEstgems("TipoNota") + PFormat(TblConsEstgems("ChaveRegistro"), "#########") + SituaDocFiscal
        ContabilCalcular = ""
        ProprioTerceiros = ""
        If TblConsEstgems("TipoNotaMov") = "E" Then
            ProprioTerceiros = "T"
        Else
            ProprioTerceiros = "P"
        End If
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        FreteItem = ""
        FreteNota = ""
        AliquotaFrete = MVal(TblConsEstgems("AliquotaFrete"))
        DespAcesItem = ""
        DespAcesAliquota = 0
        DescontoItem = ""
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        Aplicacao = ""
        CCustoRat = "00000"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        PagarCalcular = ""
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        FiscaisCalcular = ""
        GnreValor = MVal(TblConsEstgems("GnreValor"))
        GnreData = TblConsEstgems("GnreData")
        GareValor = MVal(TblConsEstgems("GnreValor"))
        If MNull(TblConsEstgems("Gnre")) <> "" Then
            GarePagamento = TblConsEstgems("GnrePagto")
            GareDocumento = TblConsEstgems("Gnre")
            GareAutenticacao = TblConsEstgems("GnreAutent")
        Else
            GarePagamento = TblConsEstgems("GarePagto")
            GareDocumento = TblConsEstgems("Gare")
            GareAutenticacao = TblConsEstgems("GareAutent")
        End If
        GareNaoCalc = ""
        '****************************************************************************************************************************
        RegFiscal = TblConsEstgems("TipoNotaMov") + TblConsEstgems("TipoNota") + PFormat(TblConsEstgems("ChaveRegistro"), "########")
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################"
        '****************************************************************************************************************************
        '********************************************* SPED *************************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Importacao": CpoTxt(NCpo) = Importacao: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ImportacaoNumero": CpoTxt(NCpo) = ImportacaoNumero: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "IndPgto": CpoTxt(NCpo) = IndPgto: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNFE": CpoTxt(NCpo) = ChaveNfe: CpoMas(NCpo) = "A44"
        
        '****************************************************************************************************************************
        '********************************************* CADASTRO 1 *******************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A1024"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "#####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "A329"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "EtiquetaOk": CpoTxt(NCpo) = EtiquetaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueFiscalOk": CpoTxt(NCpo) = EstoqueFiscalOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = PagarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* CONTABIL 2 *******************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "999######": DocPos = NCpo
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoPg": CpoTxt(NCpo) = TipoMovimentoPg: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevido": CpoTxt(NCpo) = IcmsDevido: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversas": CpoTxt(NCpo) = DespDiversas: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoProduto": CpoTxt(NCpo) = DescontoProduto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "PautaFiscal": CpoTxt(NCpo) = PautaFiscal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "AReceber": CpoTxt(NCpo) = AReceber: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsEstgems("BasePis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsEstgems("ValorPis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsEstgems("BaseCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsEstgems("ValorCofins")): CpoMas(NCpo) = "999999999999#.##"
        
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ProprioTerceiros": CpoTxt(NCpo) = ProprioTerceiros: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteNota": CpoTxt(NCpo) = FreteNota: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesItem": CpoTxt(NCpo) = DespAcesItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesAliquota": CpoTxt(NCpo) = DespAcesAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        NCpo = NCpo + 1: Cpo(NCpo) = "CCustoRat": CpoTxt(NCpo) = CCustoRat: CpoMas(NCpo) = "#####"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarCalcular": CpoTxt(NCpo) = PagarCalcular: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareValor": CpoTxt(NCpo) = GareValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = GareNaoCalc: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GarePagamento": CpoTxt(NCpo) = GarePagamento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareDocumento": CpoTxt(NCpo) = GareDocumento: CpoMas(NCpo) = "A14"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareAutenticacao": CpoTxt(NCpo) = GareAutenticacao: CpoMas(NCpo) = "A25"
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Sistema": CpoTxt(NCpo) = PFormat(TblConsEstgems("ChaveRegistro"), "##########"): CpoMas(NCpo) = "A10"
        '****************************************************************************************************************************
        SQL = "INSERT INTO EstGems(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " ESTGEMSFISCAIS (" + Chr(13)
        SQL = SQL + "                 REGISTRO," + Chr(13)
        SQL = SQL + "                 ALIQUOTA," + Chr(13)
        SQL = SQL + "                 CST," + Chr(13)
        SQL = SQL + "                 ICMSBASE," + Chr(13)
        SQL = SQL + "                 REDUCAOICMS," + Chr(13)
        SQL = SQL + "                 ICMSST," + Chr(13)
        SQL = SQL + "                 ICMSIsento," + Chr(13)
        SQL = SQL + "                 ICMSOutras," + Chr(13)
        SQL = SQL + "                 IPIBASE," + Chr(13)
        SQL = SQL + "                 IPIIsento," + Chr(13)
        SQL = SQL + "                 IPIOutras," + Chr(13)
        SQL = SQL + "                 IPICREDITO," + Chr(13)
        SQL = SQL + "                 TipoMovimento," + Chr(13)
        SQL = SQL + "                 CFOP," + Chr(13)
        SQL = SQL + "                 DECRETO," + Chr(13)
        SQL = SQL + "                 IPIImposto," + Chr(13)
        SQL = SQL + "                 ICMSImposto," + Chr(13)
        SQL = SQL + "                 PISBASE," + Chr(13)
        SQL = SQL + "                 PIS," + Chr(13)
        SQL = SQL + "                 COFINSBASE," + Chr(13)
        SQL = SQL + "                 COFINS" + Chr(13)
        SQL = SQL + "                )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + "  NVL(V.ALIQUOTA,0)," + Chr(13)
        SQL = SQL + "  NVL(V.CSTICMS,0)," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.BASEICMS,0))," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.VALORREDUCAO,0))," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.ICMSST_REL,0)) AS ICMSST," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.ICMSIsento,0)) AS ICMSIsento," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.ICMSOutras,0)) AS ICMSOutras," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.BASEIPI,0)) AS BASEIPI," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.IPIIsento,0)) AS IPIIsento," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.IPIOutras,0)) AS IPIOutras," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.IPICREDITO,0)) AS IPICREDITO," + Chr(13)
        SQL = SQL + " " + MSqlStr(TipoMovimento) + "," + Chr(13)
        SQL = SQL + " REPLACE(V.CFOP,'.','')," + Chr(13)
        SQL = SQL + " '0000'," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.IPICREDITO,0)) AS IPIImposto," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.ICMSImposto,0)) AS ICMSImposto," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.PISBASE,0)) AS PISBASE," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.PIS,0)) AS PIS," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.COFINSBASE,0)) AS COFINSBASE," + Chr(13)
        SQL = SQL + "  SUM(NVL(V.COFINS,0)) AS COFINS" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_FISCAIS" + Link + " V," + CaminhoSistemaTerceiros + ".LOJA" + Link + " L" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   V.TipoNota =  " + MSqlStr(TblConsEstgems("TipoNota")) + Chr(13)
        SQL = SQL + " AND   V.TipoNotaMov =  " + MSqlStr(TblConsEstgems("TipoNotaMov")) + Chr(13)
        SQL = SQL + " AND   V.Loja = L.Codigo" + Chr(13)                                 ' JUNIOR PEDIU PRA MUDAR AQUI
        SQL = SQL + " AND   L.NumeroLoja = " + MSqlStr(EmpresaOrigem) + Chr(13)
        SQL = SQL + " AND   V.DataEmissao =  " + MSqlDat(TblConsEstgems("DataEmissao")) + Chr(13)
        SQL = SQL + " GROUP BY " + MSqlStr(Registro) + ",V.Aliquota,V.CSTIcms," + MSqlStr(TipoMovimento) + ",REPLACE(V.CFOP,'.',''),'0000'"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " SUM(Total)" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   TipoNota =  " + MSqlStr(TblConsEstgems("TipoNota")) + Chr(13)
        SQL = SQL + " AND   TipoNotaMov =  " + MSqlStr(TblConsEstgems("TipoNotaMov"))
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) > 0 Then
            PerDespAces = DespAces / TblCons(0)
            PerSegFrete = SegFrete / TblCons(0)
        Else
            PerDespAces = 0
            PerSegFrete = 0
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        '********************************************* DESCONTOS ********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO EstGemsDesc (Registro,TipoMovimento,Valor,TipoRetencao)" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(Registro) + ","
        SQL = SQL + " TRIM(TO_CHAR(TipoMovimentacao,'000'))" + "," + Chr(13)
        SQL = SQL + " Valor,TipoRetencao" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_RETENCOES" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro"))
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        '*********************************************** ITENS **********************************************************************
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " EstGemsItem (" + Chr(13)
        SQL = SQL + "               Registro," + Chr(13)
        SQL = SQL + "               Produto," + Chr(13)
        SQL = SQL + "               Quantidade," + Chr(13)
        SQL = SQL + "               Unitario," + Chr(13)
        SQL = SQL + "               Ipi," + Chr(13)
        SQL = SQL + "               Icms," + Chr(13)
        SQL = SQL + "               SegFrete," + Chr(13)
        SQL = SQL + "               Desconto," + Chr(13)
        SQL = SQL + "               BaseIpi," + Chr(13)
        SQL = SQL + "               BaseIcms," + Chr(13)
        SQL = SQL + "               ValorIcms," + Chr(13)
        SQL = SQL + "               Reducao," + Chr(13)
        SQL = SQL + "               Custo," + Chr(13)
        SQL = SQL + "               Etiqueta," + Chr(13)
        SQL = SQL + "               Estoque," + Chr(13)
        SQL = SQL + "               DespAces," + Chr(13)
        SQL = SQL + "               Embalagem," + Chr(13)
        SQL = SQL + "               Sequencia," + Chr(13)
        SQL = SQL + "               Total," + Chr(13)
        SQL = SQL + "               DescontoRat," + Chr(13)
        SQL = SQL + "               DescontOper," + Chr(13)
        SQL = SQL + "               PisBase," + Chr(13)
        SQL = SQL + "               Pis," + Chr(13)
        SQL = SQL + "               CofinsBase," + Chr(13)
        SQL = SQL + "               Cofins," + Chr(13)
        SQL = SQL + "               Decreto," + Chr(13)
        SQL = SQL + "               Cfop," + Chr(13)
        SQL = SQL + "               Cst," + Chr(13)
        SQL = SQL + "               BaseSt," + Chr(13)
        SQL = SQL + "               ValorSt," + Chr(13)
        SQL = SQL + "               BaseIcmsSt," + Chr(13)
        SQL = SQL + "               ValorIcmsSt," + Chr(13)
        SQL = SQL + "               CstPis," + Chr(13)
        SQL = SQL + "               CstCofins," + Chr(13)
        SQL = SQL + "               CstIpi," + Chr(13)
        SQL = SQL + "               AliquotaPis," + Chr(13)
        SQL = SQL + "               AliquotaCofins" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                     'REGISTRO
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                                            'PRODUTO
        SQL = SQL + " SUM(V.Quantidade)," + Chr(13)                                                             'QUANTIDADE
        SQL = SQL + " SUM(V.Total)/SUM(V.Quantidade)," + Chr(13)                                                'UNITARIO
        SQL = SQL + " SUM(V.Ipi)," + Chr(13)                                                                    'IPI
        SQL = SQL + " MAX(V.Icms)," + Chr(13)                                                                   'ICMS
        SQL = SQL + " SUM(V.Total) *" + MSqlNum(PerSegFrete) + "," + Chr(13)                                    'SEGFRETE
        'SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " SUM(V.Desconto)," + Chr(13)                                                               'DESCONTO
        SQL = SQL + " SUM(V.BaseIpi)," + Chr(13)                                                                'BASEIPI
        SQL = SQL + " SUM(V.BaseIcms)," + Chr(13)                                                               'BASEICMS
        SQL = SQL + " SUM(V.ValorIcms)," + Chr(13)                                                              'VALORICMS
        SQL = SQL + " MAX(V.Reducao)," + Chr(13)                                                                'REDUCAO
        SQL = SQL + " MAX(V.Custo)," + Chr(13)                                                                  'CUSTO
        SQL = SQL + " MAX(V.Etiqueta)," + Chr(13)                                                               'ETIQUETA
        SQL = SQL + " MAX(V.Estoque)," + Chr(13)                                                                'ESTOQUE
        SQL = SQL + " SUM(V.Total) *" + MSqlNum(PerDespAces) + "," + Chr(13)                                    'DESPACES
        SQL = SQL + " SUM(V.Embalagem)/SUM(V.Quantidade)," + Chr(13)                                            'EMBALAGEM
        SQL = SQL + " MAX(V.Sequencia)," + Chr(13)                                                              'SEQUENCIA
        SQL = SQL + " SUM(V.Total)," + Chr(13)                                                                  'TOTAL
        SQL = SQL + " MAX(V.DescontoRat)," + Chr(13)                                                            'DESCONTORAT
        SQL = SQL + " MAX(V.DescontOper)," + Chr(13)                                                            'DESCONTOPER
        SQL = SQL + " SUM(V.PisBase)," + Chr(13)                                                                'PISBASE
        SQL = SQL + " SUM(V.Pis)," + Chr(13)                                                                    'PIS
        SQL = SQL + " SUM(V.CofinsBase)," + Chr(13)                                                             'COFINSBASE
        SQL = SQL + " SUM(V.Cofins)," + Chr(13)                                                                 'COFINS
        SQL = SQL + " REPLACE(V.Cfop,'.','')" + "," + Chr(13)                                                   'DECRETO
        SQL = SQL + " REPLACE(V.Cfop,'.','')" + "," + Chr(13)                                                   'CFOP
        SQL = SQL + " V.CstIcms" + "," + Chr(13)                                                                'CST
        SQL = SQL + " 0," + Chr(13)                                                                             'BASEST
        SQL = SQL + " 0," + Chr(13)                                                                             'VALORST
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                             'BASEICMSST
        SQL = SQL + " SUM(V.ValorIcmsSt)," + Chr(13)                                                            'VALORICMSST
        SQL = SQL + " V.CstPis," + Chr(13)                                                                      'CSTPIS
        SQL = SQL + " V.CstCofins," + Chr(13)                                                                   'CSTCOFINS
        SQL = SQL + " V.CstIpi," + Chr(13)                                                                      'CSTIPI
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                     'ALIQUOTAPIS
        SQL = SQL + " V.AliqCofins" + Chr(13)                                                                   'ALIQUOTACOFINS
        SQL = SQL + " FROM  " + CaminhoSistemaTerceiros + ".VI_SL_ENTRADAS_PRODUTOS" + Link + " V,CadProduto P," + CaminhoSistemaTerceiros + ".LOJA" + Link + " L" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " AND   V.TipoNota = " + MSqlStr(TblConsEstgems("TipoNota")) + Chr(13)
        SQL = SQL + " AND   V.TipoNotaMov = " + MSqlStr(TblConsEstgems("TipoNotaMov")) + Chr(13)
        SQL = SQL + " AND   V.Quantidade <> 0" + Chr(13)
        SQL = SQL + " AND   V.Loja = L.Codigo" + Chr(13)
        SQL = SQL + " AND   L.NumeroLoja = " + MSqlStr(EmpresaOrigem) + Chr(13)
        SQL = SQL + " AND   V.Data =  " + MSqlDat(TblConsEstgems("Data")) + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo,V.Cfop,V.CstIcms,V.cstpis,V.cstcofins,V.cstipi,V.AliqPis,V.AliqCofins"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
1000
        TblConsEstgems.MoveNext
    Wend
    Set TblConsEstgems = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Pedidos()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Sistema = "Pedidos"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
     If ChkLimpar.Value = 1 Or PLstCount(ListaChave) <> 0 Then
        SQL = " DELETE VendaPedidoFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoComissao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoParcela " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedidoServ " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaPedido " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaPedido " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        AbreTabela.SqlSELECT (SQL)
    End If
    SQL = "SELECT Max(Registro) AS Registro FROM VendaPedido"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaPedido("Registro")) Then
        Registro = TblWorkEmp("Empresa") + "000000"
    Else
        Registro = CStr(Val(TblVendaPedido("Registro")))
    End If
    Set TblVendaPedido = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO" + Link + " VI" + Chr(13)
    SQL = SQL + " WHERE VI.Empresa = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   VI.Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    If PLstCount(ListaChave) <> 0 Then
        SQL = SQL + PLstSel("A", ListaChave, 10, "L", True, "ChaveRegistro") + Chr(13)
    End If
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " NOT EXISTS (" + Chr(13)
    SQL = SQL + "             SELECT 1 FROM VendaPedido VP" + Chr(13)
    SQL = SQL + "             WHERE VP.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "             AND   VP.DataPedido BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "             AND   VP.RegFiscal = TRIM(TO_CHAR(NVL(Vi.ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "             )" + Chr(13)
    SQL = SQL + "  ORDER BY VI.Data,VI.ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsVendaPedido = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsVendaPedido.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "########")
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        DataPedido = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        DataMovimento = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        If Left(TblConsVendaPedido("Cfop"), 1) < "5" Then
           EntSai = "E"
        Else
           EntSai = "S"
        End If
        Empresa = PFormat(TblConsVendaPedido("Empresa"), "##")
        Condicao = "00"
        Comissao = 0
        EmitidoOk = ""
        BoletoOk = ""
        ChaveNfe = MNull(TblConsVendaPedido("NotaE"))
        Serie = "1"
        Nota = TblConsVendaPedido("NumeroNota")
        ContabilCalcular = ""
        '************************************************************************************************************************
        SQL = " SELECT Codigo FROM CodPessoas" + Chr(13)
        SQL = SQL + " WHERE Tipo = " + MSqlStr("DES") + Chr(13)
        SQL = SQL + " AND   Pessoas = " + MSqlNum(TblConsVendaPedido("Destino")) + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
      
        Destinatario = TblCons("Codigo")
        '************************************************************************************************************************
        Transportador = "00000-0/000"
        Placa = ""
        Frete = "1"
        Associado = "0000"
        DocVinculo = ""
        Prazo = "0"
        Ipi = TblConsVendaPedido("ValorIpi")
        Icms = TblConsVendaPedido("ValorIcms")
        OutrosDescontos = TblConsVendaPedido("OutrosDescontos")
        SegFrete = TblConsVendaPedido("ValorSeguro") + TblConsVendaPedido("ValorFrete")
        Desconto = TblConsVendaPedido("Desconto")
        DespAces = TblConsVendaPedido("Despesas")
        BaseIpi = TblConsVendaPedido("BaseIpi")
        BaseIcms = TblConsVendaPedido("BaseIcms")
        BaseIcmsSt = TblConsVendaPedido("ValorBaseIcmsSt")
        IcmsSt = TblConsVendaPedido("ValorIcmsSt")
        BaseIcmsDevSt = TblConsVendaPedido("ValorBaseIcmsStDev")
        IcmsDevSt = TblConsVendaPedido("ValorIcmsStDev")
        VrServicos = TblConsVendaPedido("ValorServicos")
        VrIss = TblConsVendaPedido("Iss")
        ValorContabil = TblConsVendaPedido("ValorTotal")
        ValorTotal = TblConsVendaPedido("ValorTotal")
        ValorGlobal = TblConsVendaPedido("ValorTotal")
        TipoMovimento = TblConsVendaPedido("TipoMovimentacao")
        Cfop = Replace(TblConsVendaPedido("Cfop"), ".", "")
        UsuarioCadastro = UsuarioOracle
        BloqueioFinal = ""
        GemsOk = ""
        ObservacaoFiscal = ""
        ObservacaoDecreto = ""
        '****************************************************************************************************************************
        SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_OBS_FISCAL" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(TblConsVendaPedido("ChaveRegistro"))
        Set TblConsVendaPedidoObs = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsVendaPedidoObs.EOF) Then
            'ObservacaoDecreto = "REF.NF:" + Nota + " " + Serie + "|" + TblConsVendaPedidoObs("Mensagem1") + " " + MNull(TblConsVendaPedidoObs("ObsFiscal"))
            ObservacaoDecreto = "REF.NF:" + Nota + " " + Serie + "|" + MNull(TblConsVendaPedidoObs("ObsFiscal"))
        End If
        Set TblConsVendaPedidoObs = Nothing
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        FreteItem = ""
        DescontoItem = ""
        PesoLiquido = 0
        PesoBruto = 0
        Volume = 0
        Numero = 0
        '************************************************************************************************************************
        '********************************************* PARCELA 3 ****************************************************************
        '************************************************************************************************************************
        DataBaseFatura = Format(TblConsVendaPedido("Data"), "DD/MM/YYYY")
        FormaPgto = "00"
        Locais = "00"
        ParcelaCalcular = ""
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblConsVendaPedido("ChaveRegistro"))
        DescricaoComplementar = ""
        DescricaoComplementarOk = ""
        COMPLEMENTO = ""
        ConferidoOk = "X"
        FaturaOk = "X"
        EstoqueOk = "X"
        ReceberOk = "X"
        DuplicataOk = "X"
        If TblConsVendaPedido("Status") = "C" Then
            CanceladoOk = "X"
        Else
            CanceladoOk = ""
        End If
        '************************************************************************************************************************
        '********************************************* FISCAIS 5 ****************************************************************
        '************************************************************************************************************************
        FiscaisCalcular = ""
        RegFiscal = PFormat(TblConsVendaPedido("ChaveRegistro"), "##########")
        '************************************************************************************************************************
        '********************************************* COMISSAO 6 ***************************************************************
        '************************************************************************************************************************
        ComissaoCalcular = ""
        '************************************************************************************************************************
        '********************************************* SPED *********************************************************************
        '************************************************************************************************************************
        IndPgto = MNull(TblConsVendaPedido("Ind_Pagto"))
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(Cfop)
        Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
        If TblConsCfop.EOF Then
            Me.Hide
            Screen.MousePointer = 0
            MsgBox "NÃO CADASTRADO CFOP : " + Cfop + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            GoTo 1000
            Set TblConsCfop = Nothing
        End If
        Set TblConsCfop = Nothing
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        NCpo = 0
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "DataPedido": CpoTxt(NCpo) = DataPedido: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DataMovimento": CpoTxt(NCpo) = DataMovimento: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "EntSai": CpoTxt(NCpo) = EntSai: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Condicao": CpoTxt(NCpo) = Condicao: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = Comissao: CpoMas(NCpo) = "99#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmitidoOk": CpoTxt(NCpo) = EmitidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "BoletoOk": CpoTxt(NCpo) = BoletoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ChaveNfe ": CpoTxt(NCpo) = ChaveNfe: CpoMas(NCpo) = "A45"
        NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = Serie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "Nota": CpoTxt(NCpo) = Nota: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Destinatario": CpoTxt(NCpo) = Destinatario: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Transportador": CpoTxt(NCpo) = Transportador: CpoMas(NCpo) = "#####-#/###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Placa": CpoTxt(NCpo) = Placa: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Frete": CpoTxt(NCpo) = Frete: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocVinculo": CpoTxt(NCpo) = DocVinculo: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A20"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "OutrosDescontos": CpoTxt(NCpo) = OutrosDescontos: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsVendaPedido("BasePis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsVendaPedido("ValorPis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsVendaPedido("BaseCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsVendaPedido("ValorCofins")): CpoMas(NCpo) = "999999999999#.##"
        
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsSt": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsDevSt": CpoTxt(NCpo) = BaseIcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevSt": CpoTxt(NCpo) = IcmsDevSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VrServicos": CpoTxt(NCpo) = VrServicos: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VrIss": CpoTxt(NCpo) = VrIss: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = ValorGlobal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "BloqueioFinal": CpoTxt(NCpo) = BloqueioFinal: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GemsOk": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoFiscal": CpoTxt(NCpo) = ObservacaoFiscal: CpoMas(NCpo) = "A4000"
        NCpo = NCpo + 1: Cpo(NCpo) = "ObservacaoDecreto": CpoTxt(NCpo) = ObservacaoDecreto: CpoMas(NCpo) = "A4000"
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PesoLiquido": CpoTxt(NCpo) = PesoLiquido: CpoMas(NCpo) = "99999999#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "PesoBruto": CpoTxt(NCpo) = PesoBruto: CpoMas(NCpo) = "99999999#.###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Volume": CpoTxt(NCpo) = Volume: CpoMas(NCpo) = "99999999#"
        NCpo = NCpo + 1: Cpo(NCpo) = "Numero": CpoTxt(NCpo) = Numero: CpoMas(NCpo) = "999999#"
        '************************************************************************************************************************
        '********************************************* PARCELA 3 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "DataBaseFatura": CpoTxt(NCpo) = DataBaseFatura: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "FormaPgto": CpoTxt(NCpo) = FormaPgto: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ParcelaCalcular": CpoTxt(NCpo) = ParcelaCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementar": CpoTxt(NCpo) = DescricaoComplementar: CpoMas(NCpo) = "A2048"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescricaoComplementarOk": CpoTxt(NCpo) = DescricaoComplementarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Complemento": CpoTxt(NCpo) = COMPLEMENTO: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FaturaOk": CpoTxt(NCpo) = FaturaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DuplicataOk": CpoTxt(NCpo) = DuplicataOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CanceladoOk: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* FISCAIS 5 ****************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "##########"
        '************************************************************************************************************************
        '********************************************* COMISSAO 6 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "ComissaoCalcular": CpoTxt(NCpo) = ComissaoCalcular: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        '********************************************* SPED *********************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "IndPgto": CpoTxt(NCpo) = IndPgto: CpoMas(NCpo) = "A1"

        SQL = "INSERT INTO VendaPedido(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        If MNull(CanceladoOk) = "" Then
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VENDAPEDIDOFISCAIS (" + Chr(13)
            SQL = SQL + "                     REGISTRO," + Chr(13)
            SQL = SQL + "                     ALIQUOTA," + Chr(13)
            SQL = SQL + "                     CST," + Chr(13)
            SQL = SQL + "                     ICMSBASE," + Chr(13)
            SQL = SQL + "                     REDUCAOICMS," + Chr(13)
            SQL = SQL + "                     ICMSST," + Chr(13)
            SQL = SQL + "                     ICMSIsento," + Chr(13)
            SQL = SQL + "                     ICMSOutras," + Chr(13)
            SQL = SQL + "                     IPIBASE," + Chr(13)
            SQL = SQL + "                     IPIIsento," + Chr(13)
            SQL = SQL + "                     IPIOutras," + Chr(13)
            SQL = SQL + "                     IPICREDITO," + Chr(13)
            SQL = SQL + "                     TipoMovimento," + Chr(13)
            SQL = SQL + "                     CFOP," + Chr(13)
            SQL = SQL + "                     DECRETO," + Chr(13)
            SQL = SQL + "                     ICMSImposto," + Chr(13)
            SQL = SQL + "                     IPIImposto," + Chr(13)
            SQL = SQL + "                     PISBASE," + Chr(13)
            SQL = SQL + "                     PIS," + Chr(13)
            SQL = SQL + "                     COFINSBASE," + Chr(13)
            SQL = SQL + "                     COFINS"
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + "  NVL(ALIQUOTA,0)," + Chr(13)
            SQL = SQL + "  NVL(CSTICMS,0)," + Chr(13)
            SQL = SQL + "  NVL(ICMSBASE,0)," + Chr(13)
            SQL = SQL + "  NVL(VALORREDUCAO,0)," + Chr(13)
            SQL = SQL + "  NVL(ICMSST,0)," + Chr(13)
            SQL = SQL + "  NVL(ICMSIsento,0)," + Chr(13)
            SQL = SQL + "  NVL(ICMSOutras,0)," + Chr(13)
            SQL = SQL + "  NVL(IPIBASE,0)," + Chr(13)
            SQL = SQL + "  NVL(IPIIsento,0)," + Chr(13)
            SQL = SQL + "  NVL(IPIOutras,0)," + Chr(13)
            SQL = SQL + "  NVL(IPICREDITO,0)," + Chr(13)
            SQL = SQL + " TRIM(TO_CHAR(TIPOMOVIMENTACAO,'000'))," + Chr(13)
            SQL = SQL + " REPLACE(CFOP,'.','')," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + "  NVL(ICMSImposto,0)," + Chr(13)
            SQL = SQL + "  NVL(IPICredito,0)," + Chr(13)
            SQL = SQL + "  NVL(PISBASE,0)," + Chr(13)
            SQL = SQL + "  NVL(PIS,0)," + Chr(13)
            SQL = SQL + "  NVL(COFINSBASE,0)," + Chr(13)
            SQL = SQL + "  NVL(COFINS,0)" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_FISCAIS" + Link + Chr(13)
            SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal)
            AbreTabela.SqlSELECT (SQL)
        Else
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " VENDAPEDIDOFISCAIS (" + Chr(13)
            SQL = SQL + "                     REGISTRO," + Chr(13)
            SQL = SQL + "                     ALIQUOTA," + Chr(13)
            SQL = SQL + "                     CST," + Chr(13)
            SQL = SQL + "                     ICMSBASE," + Chr(13)
            SQL = SQL + "                     ICMSST," + Chr(13)
            SQL = SQL + "                     ICMSIsento," + Chr(13)
            SQL = SQL + "                     ICMSOutras," + Chr(13)
            SQL = SQL + "                     IPIBASE," + Chr(13)
            SQL = SQL + "                     IPIIsento," + Chr(13)
            SQL = SQL + "                     IPIOutras," + Chr(13)
            SQL = SQL + "                     IPICREDITO," + Chr(13)
            SQL = SQL + "                     TipoMovimento," + Chr(13)
            SQL = SQL + "                     CFOP," + Chr(13)
            SQL = SQL + "                     DECRETO," + Chr(13)
            SQL = SQL + "                     ICMSImposto," + Chr(13)
            SQL = SQL + "                     IPIImposto," + Chr(13)
            SQL = SQL + "                     PISBASE," + Chr(13)
            SQL = SQL + "                     PIS," + Chr(13)
            SQL = SQL + "                     COFINSBASE," + Chr(13)
            SQL = SQL + "                     COFINS"
            SQL = SQL + "                    )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  000," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + " '000'," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + " '0000'," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0," + Chr(13)
            SQL = SQL + "  0" + Chr(13)
            SQL = SQL + " FROM DUAL"
            AbreTabela.SqlSELECT (SQL)
        End If
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAPEDIDOITEM (" + Chr(13)
        SQL = SQL + "                  REGISTRO," + Chr(13)
        SQL = SQL + "                  PRODUTO," + Chr(13)
        SQL = SQL + "                  QUANTIDADE," + Chr(13)
        SQL = SQL + "                  UNITARIO," + Chr(13)
        SQL = SQL + "                  IPI," + Chr(13)
        SQL = SQL + "                  ICMS," + Chr(13)
        SQL = SQL + "                  SEGFRETE," + Chr(13)
        SQL = SQL + "                  DESCONTO," + Chr(13)
        SQL = SQL + "                  BASEIPI," + Chr(13)
        SQL = SQL + "                  BASEICMS," + Chr(13)
        SQL = SQL + "                  VALORICMS," + Chr(13)
        SQL = SQL + "                  REDUCAO," + Chr(13)
        SQL = SQL + "                  VOLUME," + Chr(13)
        SQL = SQL + "                  CUSTO," + Chr(13)
        SQL = SQL + "                  PEDIDO," + Chr(13)
        SQL = SQL + "                  NOME," + Chr(13)
        SQL = SQL + "                  UNIDADE," + Chr(13)
        SQL = SQL + "                  TOTAL," + Chr(13)
        SQL = SQL + "                  PISBASE," + Chr(13)
        SQL = SQL + "                  PIS," + Chr(13)
        SQL = SQL + "                  COFINSBASE," + Chr(13)
        SQL = SQL + "                  COFINS," + Chr(13)
        SQL = SQL + "                  DECRETO," + Chr(13)
        SQL = SQL + "                  VALORIPI," + Chr(13)
        SQL = SQL + "                  CODOFICIAL," + Chr(13)
        SQL = SQL + "                  CFOP," + Chr(13)
        SQL = SQL + "                  CST," + Chr(13)
        SQL = SQL + "                  BASEST," + Chr(13)
        SQL = SQL + "                  VALORST," + Chr(13)
        SQL = SQL + "                  BASEICMSST," + Chr(13)
        SQL = SQL + "                  VALORICMSST," + Chr(13)
        SQL = SQL + "                  CSTPIS," + Chr(13)
        SQL = SQL + "                  CSTCOFINS," + Chr(13)
        SQL = SQL + "                  CSTIPI," + Chr(13)
        SQL = SQL + "                  AliquotaPis," + Chr(13)
        SQL = SQL + "                  AliquotaCofins" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)                                                  'REGISTRO
        SQL = SQL + " P.Codigo AS Codigo," + Chr(13)                                                         'PRODUTO
        SQL = SQL + " NVL(SUM(V.QUANTIDADE),0)  AS QUANTIDADE," + Chr(13)                                    'QUANTIDADE
        SQL = SQL + " NVL(SUM(V.QUANTIDADE * UNITARIO) / SUM(DECODE(V.QUANTIDADE,0,1)),0) AS UNITARIO," + Chr(13)          'UNITARIO
        SQL = SQL + " NVL(MAX(V.IPI),0)  AS IPI," + Chr(13)                                                  'IPI
        SQL = SQL + " NVL(MAX(V.ICMS),0)  AS ICMS," + Chr(13)                                                'ICMS
        SQL = SQL + " NVL(SUM(V.SegFrete),0)  AS SegFrete," + Chr(13)                                        'SEGFRETE
        SQL = SQL + " NVL(SUM(V.DESCONTO),0)  AS DESCONTO," + Chr(13)                                        'DESCONTO
        SQL = SQL + " NVL(SUM(V.BASEIPI),0)  AS BASEIPI," + Chr(13)                                          'BASEIPI
        SQL = SQL + " NVL(SUM(V.BASEICMS),0)  AS BASEICMS," + Chr(13)                                        'BASEICMS
        SQL = SQL + " NVL(SUM(V.VALORICMS),0)  AS VALORICMS," + Chr(13)                                      'VALORICMS
        SQL = SQL + " NVL(SUM(V.REDUCAO),0)  AS REDUCAO," + Chr(13)                                          'REDUCAO
        SQL = SQL + " NVL(SUM(V.VOLUME),0)  AS VOLUME," + Chr(13)                                            'VOLUME
        SQL = SQL + " NVL(SUM(V.CUSTO),0)  AS CUSTO," + Chr(13)                                              'CUSTO
        SQL = SQL + " NVL(MAX(V.PEDIDO),0)  AS PEDIDO," + Chr(13)                                            'PEDIDO
        SQL = SQL + " SUBSTR(MAX(V.NOME),1,40) AS NOME," + Chr(13)                                           'NOME
        SQL = SQL + " MAX(V.UNIDADE)  AS UNIDADE," + Chr(13)                                                 'UNIDADE
        SQL = SQL + " NVL(SUM(V.TOTAL),0)  AS TOTAL," + Chr(13)                                              'TOTAL
        SQL = SQL + " NVL(SUM(V.PISBASE),0)  AS PISBASE," + Chr(13)                                          'PISBASE
        SQL = SQL + " NVL(SUM(V.PIS),0)  AS PIS," + Chr(13)                                                  'PIS
        SQL = SQL + " NVL(SUM(V.COFINSBASE),0)  AS COFINSBASE," + Chr(13)                                    'COFINSBASE
        SQL = SQL + " NVL(SUM(V.COFINS),0)  AS COFINS," + Chr(13)                                            'COFINS
        SQL = SQL + " NVL(MAX(V.DECRETO),0)  AS DECRETO," + Chr(13)                                          'DECRETO
        SQL = SQL + " NVL(SUM(V.VALORIPI),0)  AS VALORIPI," + Chr(13)                                        'VALORIPI
        SQL = SQL + " P.Codigo," + Chr(13)                                                                   'CODOFICIAL
        SQL = SQL + " REPLACE(V.Cfop,'.','')" + "," + Chr(13)                                                'CFOP
        SQL = SQL + " V.CstIcms" + "," + Chr(13)                                                             'CST
        SQL = SQL + " NVL(SUM(V.BASEST),0)  AS BASEST," + Chr(13)                                            'BASEST
        SQL = SQL + " NVL(SUM(V.VALORST),0)  AS VALORST," + Chr(13)                                          'VALORST
        SQL = SQL + " SUM(V.BaseIcmsSt)," + Chr(13)                                                          'BASEICMSST
        SQL = SQL + " SUM(V.ValorIcmsSt)," + Chr(13)                                                         'VALORICMSST
        SQL = SQL + " V.CstPis," + Chr(13)                                                                   'CSTPIS
        SQL = SQL + " V.CstCofins," + Chr(13)                                                                'CSTCOFINS
        SQL = SQL + " V.CstIpi," + Chr(13)                                                                   'CSTIPI
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                  'ALIQUOTAPIS
        SQL = SQL + " V.AliqCofins" + Chr(13)                                                                'ALIQUOTACOFINS
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASPEDIDO_PRODUTOS" + Link + " V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + "  P.Codigo,V.Cfop, V.CstIcms,V.CstPis,V.CstCofins,V.CstIpi,V.AliqPis,V.AliqCofins"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
1000
        TblConsVendaPedido.MoveNext
    Wend
    Set TblConsVendaPedido = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Ecfs()
    '****************************************************************************************************************************
    Dim CpoTxt(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim Cpo(99) As Variant
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Sistema = "Ecfs"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Or PLstCount(ListaChave) <> 0 Then
        SQL = " DELETE VendaEcfFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfDist " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfProd " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupom " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcfCupomItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM VendaEcf " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + "                    " + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE VendaEcf " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        If PLstCount(ListaChave) <> 0 Then
            SQL = SQL + PLstSel("A", ListaChave, 10, "L", True, "RegFiscal") + Chr(13)
        End If
        AbreTabela.SqlSELECT (SQL)
    End If
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaEcf("Registro")) Then
        Registro = TblWorkEmp("Empresa") + "000000"
    Else
        Registro = CStr(Val(TblVendaEcf("Registro")))
    End If
    Set TblVendaEcf = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   TRIM(TO_CHAR(NVL(ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "                      NOT IN (" + Chr(13)
    SQL = SQL + "                              SELECT RegFiscal FROM VendaEcf " + Chr(13)
    SQL = SQL + "                              WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                              AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                              AND   RegFiscal IS NOT NULL" + Chr(13)
    If TxtChave <> "" Then SQL = SQL + "                              AND   ChaveRegistro = " + MSqlNum(TxtChave) + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsVendaEcf = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsVendaEcf.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "########")
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        'If TblConsVendaEcf("ChaveRegistro") = "126674" Then '----- TESTE
        '    A = A
        'End If
        Data = Format(TblConsVendaEcf("Data"), "DD/MM/YYYY")
        Empresa = PFormat(TblConsVendaEcf("Empresa"), "##")
        Ecf = PFormat(TblConsVendaEcf("Ecf"), "###")
        Inicial = PFormat(TblConsVendaEcf("NumeracaoInicial"), "######")
        Final = PFormat(TblConsVendaEcf("NumeracaoFinal"), "######")
        RegFiscal = PFormat(TblConsVendaEcf("ChaveRegistro"), "##########")
        Icms = MNull(TblConsVendaEcf("ValorIcms"))
        Cancelado = MNull(TblConsVendaEcf("ValorVcancelamentos"))
        Desconto = MNull(TblConsVendaEcf("Desconto"))
        DescontoRateio = 0
        BaseIcms = MNull(TblConsVendaEcf("BaseIcms"))
        BaseIcmsSt = MNull(TblConsVendaEcf("ValorBaseIcmsSt"))
        IcmsSt = MNull(TblConsVendaEcf("ValorIcmsSt"))
        ValorContabil = MNull(TblConsVendaEcf("ValorTotal"))
        ValorTotal = MNull(TblConsVendaEcf("ValorTotal") + MNull(TblConsVendaEcf("ValorVcancelamentos")))
        Associado = "0000"
        Comissao = 0
        ValorGlobal = MNull(TblConsVendaEcf("ValorTotal"))
        TipoMovimento = PFormat(TblConsVendaEcf("TipoMovimentacao"), "###")
        Cfop = PFormat(TblConsVendaEcf("Cfop"), "####")
        UsuarioCadastro = UsuarioOracle
        SQL = "SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_MAPARESUMO" + Link + Chr(13)
        SQL = SQL + "WHERE CHAVE = " + PFormat(TblConsVendaEcf("ChaveRegistro"), "##########")
        Set TblConsMaparesumo = AbreTabela.SqlSELECT(SQL)
        Contador = PFormat(TblConsMaparesumo("Cro"), "###")
        ContadorZ = PFormat(TblConsMaparesumo("Crz"), "######")
        ContadorOrdem = PFormat(TblConsMaparesumo("Num_Coo_Fin"), "######")
        GtFinal = MNull(TblConsMaparesumo("GT_Fin"))
        VendaBruta = MNull(TblConsMaparesumo("Vl_Brt"))
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        '********************************************* FISCAIS 3 ****************************************************************
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblConsVendaEcf("ChaveRegistro"))
        ConferidoOk = "X"
        GerencialOk = ""
        GemsOk = ""
        CanceladoOk = ""
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        SQL = "SELECT Codigo FROM LivCfop WHERE Codigo = " + MSqlStr(Cfop)
        Set TblConsCfop = AbreTabela.SqlSELECT(SQL)
        If TblConsCfop.EOF Then
            Me.Hide
            Screen.MousePointer = 0
            MsgBox "NÃO CADASTRADO CFOP : " + Cfop + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            GoTo 1000
            Set TblConsCfop = Nothing
        End If
        Set TblConsCfop = Nothing
        '************************************************************************************************************************
        '************************************************************************************************************************
        '************************************************************************************************************************
        NCpo = 0
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = Ecf: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Inicial": CpoTxt(NCpo) = Inicial: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Final": CpoTxt(NCpo) = Final: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "##########"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cancelado": CpoTxt(NCpo) = Cancelado: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoRateio": CpoTxt(NCpo) = DescontoRateio: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        
        NCpo = NCpo + 1: Cpo(NCpo) = "BasePis": CpoTxt(NCpo) = MVal(TblConsVendaEcf("BasePis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorPis": CpoTxt(NCpo) = MVal(TblConsVendaEcf("ValorPis")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseCofins": CpoTxt(NCpo) = MVal(TblConsVendaEcf("BaseCofins")): CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorCofins": CpoTxt(NCpo) = MVal(TblConsVendaEcf("ValorCofins")): CpoMas(NCpo) = "999999999999#.##"

        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsSt": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = Comissao: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = ValorGlobal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "Contador": CpoTxt(NCpo) = Contador: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContadorZ": CpoTxt(NCpo) = ContadorZ: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContadorOrdem": CpoTxt(NCpo) = ContadorOrdem: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "GTFinal": CpoTxt(NCpo) = GtFinal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "VendaBruta": CpoTxt(NCpo) = VendaBruta: CpoMas(NCpo) = "999999999999#.##"
        '************************************************************************************************************************
        '********************************************* PRODUTO 2 ****************************************************************
        '************************************************************************************************************************
        '********************************************* FISCAIS 3 ****************************************************************
        '************************************************************************************************************************
        '********************************************* OBSERVACAO 4 *************************************************************
        '************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GerencialOk": CpoTxt(NCpo) = GerencialOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GemsOK": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CanceladoOk: CpoMas(NCpo) = "A1"
        '************************************************************************************************************************
        SQL = "INSERT INTO VendaEcf(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFFISCAIS (" + Chr(13)
        SQL = SQL + "                     REGISTRO," + Chr(13)
        SQL = SQL + "                     ALIQUOTA," + Chr(13)
        SQL = SQL + "                     CST," + Chr(13)
        SQL = SQL + "                     ICMSBASE," + Chr(13)
        SQL = SQL + "                     ICMSST," + Chr(13)
        SQL = SQL + "                     ICMSIsento," + Chr(13)
        SQL = SQL + "                     ICMSOutras," + Chr(13)
        SQL = SQL + "                     IPIBASE," + Chr(13)
        SQL = SQL + "                     IPIIsento," + Chr(13)
        SQL = SQL + "                     IPIOutras," + Chr(13)
        SQL = SQL + "                     IPICREDITO," + Chr(13)
        SQL = SQL + "                     TipoMovimento," + Chr(13)
        SQL = SQL + "                     CFOP," + Chr(13)
        SQL = SQL + "                     DECRETO," + Chr(13)
        SQL = SQL + "                     ICMSImposto," + Chr(13)
        SQL = SQL + "                     IPIImposto," + Chr(13)
        SQL = SQL + "                     PISBASE," + Chr(13)
        SQL = SQL + "                     PIS," + Chr(13)
        SQL = SQL + "                     COFINSBASE," + Chr(13)
        SQL = SQL + "                     COFINS"
        SQL = SQL + "                    )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " NVL(ALIQUOTA,0)," + Chr(13)
        SQL = SQL + " NVL(CST_ICMS,0)," + Chr(13)
        SQL = SQL + " NVL(ICMSBASE,0)," + Chr(13)
        SQL = SQL + " NVL(ICMSST,0)," + Chr(13)
        SQL = SQL + " NVL(ICMSIsento,0)," + Chr(13)
        SQL = SQL + " NVL(ICMSOutras,0)," + Chr(13)
        SQL = SQL + " NVL(IPIBASE,0)," + Chr(13)
        SQL = SQL + " NVL(IPIIsento,0)," + Chr(13)
        SQL = SQL + " NVL(IPIOutras,0)," + Chr(13)
        SQL = SQL + " NVL(IPICREDITO,0)," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(TIPOMOVIMENTACAO,'000'))," + Chr(13)
        SQL = SQL + " REPLACE(CFOP,'.','')," + Chr(13)
        SQL = SQL + " '0000'," + Chr(13)
        SQL = SQL + " NVL(ICMSImposto,0)," + Chr(13)
        SQL = SQL + " NVL(IPIImposto,0)," + Chr(13)
        SQL = SQL + " NVL(PISBASE,0)," + Chr(13)
        SQL = SQL + " NVL(PIS,0)," + Chr(13)
        SQL = SQL + " NVL(COFINSBASE,0)," + Chr(13)
        SQL = SQL + " NVL(COFINS,0)" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_FISCAIS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " SELECT DISTINCT DECODE (CODIGO,9999999,'0',CODIGO) AS PRODUTO" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " GROUP BY CODIGO" + Chr(13)
        SQL = SQL + " MINUS " + Chr(13)
        SQL = SQL + " SELECT REFERENCIA FROM CadProduto"
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
            Ms = "PRODUTOS NÃO CADASTRADOS" + Chr(13)
            TblConsProd.MoveFirst
            While Not (TblConsProd.EOF)
                Codigo = MVal(TblConsProd("Produto"))
                'Ms = Ms + "            " + PFormat(Codigo / 10, "#####-#") + Chr(13)
                'Ms = ""
                Ms = Ms + Chr(13) + "COD.LINNER  :" + PFormat(Codigo, "#####-#") + Chr(13)
                Ms = Ms + "REF.SUPERUS :" + PFormat(Codigo, "###############") + Chr(13)
                TblConsProd.MoveNext
            Wend
            Screen.MousePointer = 0
            MsgBox Ms + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
            Me.Show: DoEvents
            GoTo 1000
        End If
        '****************************************************************************************************************************
        SQL = " SELECT" + Chr(13)
        SQL = SQL + " Tipo AS Tipo," + Chr(13)
        SQL = SQL + " NVL(SUM(DESCONTO),0) AS DESCONTO," + Chr(13)
        SQL = SQL + " NVL(SUM(UNITARIO),0) AS UNITARIO," + Chr(13)
        SQL = SQL + " NVL(SUM(BASEICMS),0) AS BASEICMS," + Chr(13)
        SQL = SQL + " NVL(SUM(REDUCAO),0) AS REDUCAO," + Chr(13)
        SQL = SQL + " NVL(SUM(CUSTO),0) AS CUSTO," + Chr(13)
        SQL = SQL + " NVL(SUM(TOTAL),0) AS TOTAL," + Chr(13)
        SQL = SQL + " NVL(SUM(PISBASE),0) AS PISBASE," + Chr(13)
        SQL = SQL + " NVL(MAX(PIS),0) AS PIS," + Chr(13)
        SQL = SQL + " NVL(SUM(COFINSBASE),0) AS COFINSBASE," + Chr(13)
        SQL = SQL + " NVL(MAX(COFINS),0) AS COFINS," + Chr(13)
        SQL = SQL + " MAX(DECRETO) AS DECRETO"
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " Tipo" + Chr(13)
        Set TblConsProd = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsProd.EOF) Then
           TblConsProd.MoveFirst
           While Not (TblConsProd.EOF)
                    If TblConsProd("Tipo") <> "CANC" Then
                    If TblConsProd("Tipo") = "ISENT" Then Produto = MSqlStr("30000-4"): Des = "ISENTAS": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "18" Then Produto = MSqlStr("30001-2"): Des = "ALIQUOTA 18.00 %": Icms = 18: GoTo 500
                    If TblConsProd("Tipo") = "7" Then Produto = MSqlStr("30002-0"): Des = "ALIQUOTA 7.00 %": Icms = 7: GoTo 500
                    If TblConsProd("Tipo") = "12" Then Produto = MSqlStr("30003-9"): Des = "ALIQUOTA 12.00 %": Icms = 12: GoTo 500
                    If TblConsProd("Tipo") = "25" Then Produto = MSqlStr("30004-7"): Des = "ALIQUOTA 25.00 %": Icms = 25: GoTo 500
                    If TblConsProd("Tipo") = "ST" Then Produto = MSqlStr("30005-5"): Des = "SUBST.TRIBUT.": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "2.16" Then Produto = MSqlStr("30006-3"): Des = "ALIQUOTA 2.16 %": Icms = 2.16: GoTo 500
                    If TblConsProd("Tipo") = "3.1" Then Produto = MSqlStr("30007-1"): Des = "ALIQUOTA 3.10 %": Icms = 3.1: GoTo 500
                    If TblConsProd("Tipo") = "8.4" Then Produto = MSqlStr("30008-0"): Des = "ALIQUOTA 8.40 %": Icms = 8.4: GoTo 500
                    If TblConsProd("Tipo") = "ISENT" Then Produto = MSqlStr("30009-8"): Des = "OUTRAS": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "G" Then Produto = MSqlStr("30010-1"): Des = "OUTRAS": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "8" Then Produto = MSqlStr("30011-0"): Des = "ALIQUOTA 8.00 %": Icms = 8: GoTo 500
                    If TblConsProd("Tipo") = "13" Then Produto = MSqlStr("30012-8"): Des = "ALIQUOTA 13.00 %": Icms = 13: GoTo 500
                    If TblConsProd("Tipo") = "19" Then Produto = MSqlStr("30013-6"): Des = "ALIQUOTA 19.00 %": Icms = 19: GoTo 500
                    If TblConsProd("Tipo") = "26" Then Produto = MSqlStr("30014-4"): Des = "ALIQUOTA 26.00 %": Icms = 26: GoTo 500
                    If TblConsProd("Tipo") = "3" Then Produto = MSqlStr("30015-2"): Des = "ALIQUOTA 3.00 %": Icms = 3: GoTo 500
                    If TblConsProd("Tipo") = "9" Then Produto = MSqlStr("30016-0"): Des = "ALIQUOTA 9.00 %": Icms = 9: GoTo 500
                    If TblConsProd("Tipo") = "17" Then Produto = MSqlStr("30017-9"): Des = "ALIQUOTA 17.00 %": Icms = 17: GoTo 500
                    If TblConsProd("Tipo") = "27" Then Produto = MSqlStr("30018-7"): Des = "ALIQUOTA 27.00 %": Icms = 27: GoTo 500
                    If TblConsProd("Tipo") = "11" Then Produto = MSqlStr("30019-0"): Des = "ALIQUOTA 11.00 %": Icms = 11: GoTo 500
                    If TblConsProd("Tipo") = "11.9" Then Produto = MSqlStr("30019-5"): Des = "ALIQUOTA 11.90 %": Icms = 11.9: GoTo 500
                    If TblConsProd("Tipo") = "12.71" Then Produto = MSqlStr("30020-9"): Des = "ALIQUOTA 12.71 %": Icms = 12.71: GoTo 500
                    If TblConsProd("Tipo") = "7.41" Then Produto = MSqlStr("30021-7"): Des = "ALIQUOTA 7.41 %": Icms = 7.41: GoTo 500
                    If TblConsProd("Tipo") = "29" Then Produto = MSqlStr("30022-5"): Des = "ALIQUOTA 29.00 %": Icms = 29: GoTo 500
                    If TblConsProd("Tipo") = "35" Then Produto = MSqlStr("30023-3"): Des = "ALIQUOTA 35.00 %": Icms = 35: GoTo 500
                    If TblConsProd("Tipo") = "21" Then Produto = MSqlStr("30024-1"): Des = "ALIQUOTA 21.00 %": Icms = 21: GoTo 500
                    If TblConsProd("Tipo") = "20" Then Produto = MSqlStr("30025-0"): Des = "ALIQUOTA 20.00 %": Icms = 20: GoTo 500
                    If TblConsProd("Tipo") = "5.6" Then Produto = MSqlStr("30026-8"): Des = "ALIQUOTA 5.60 %": Icms = 5.6: GoTo 500
                    If TblConsProd("Tipo") = "14" Then Produto = MSqlStr("30027-6"): Des = "ALIQUOTA 14.00 %": Icms = 14: GoTo 500
                    If TblConsProd("Tipo") = "38" Then Produto = MSqlStr("30028-4"): Des = "ALIQUOTA 38.00 %": Icms = 38: GoTo 500
                    If TblConsProd("Tipo") = "18.9" Then Produto = MSqlStr("30029-9"): Des = "ALIQUOTA 18.90 %": Icms = 18.9: GoTo 500
                    If TblConsProd("Tipo") = "3.6" Then Produto = MSqlStr("30030-6"): Des = "ALIQUOTA 3.60 %": Icms = 3.6: GoTo 500
                    If TblConsProd("Tipo") = "3.2" Then Produto = MSqlStr("30031-4"): Des = "ALIQUOTA 3.20 %": Icms = 3.2: GoTo 500
                    If TblConsProd("Tipo") = "37" Then Produto = MSqlStr("30032-2"): Des = "ALIQUOTA 37.00 %": Icms = 37: GoTo 500
                    If TblConsProd("Tipo") = "23" Then Produto = MSqlStr("30033-0"): Des = "ALIQUOTA 23.00 %": Icms = 23: GoTo 500
                    If Left(TblConsProd("Tipo"), 1) = "N" Then Produto = MSqlStr("30034-9"): Des = "NÃO TRIB": Icms = 0: GoTo 500
                    If TblConsProd("Tipo") = "4.5" Then Produto = MSqlStr("30035-7"): Des = "ALIQUOTA 4.50 %": Icms = 4.5: GoTo 500
                    If TblConsProd("Tipo") = "17.5" Then Produto = MSqlStr("30036-5"): Des = "ALIQUOTA 17.50 %": Icms = 17.5: GoTo 500
                    If TblConsProd("Tipo") = "41" Then Produto = MSqlStr("30037-3"): Des = "ALIQUOTA 41.00 %": Icms = 41: GoTo 500
                    If TblConsProd("Tipo") = "5" Then Produto = MSqlStr("30038-1"): Des = "ALIQUOTA 5.00 %": Icms = 5: GoTo 500
                    If TblConsProd("Tipo") = "8.8" Then Produto = MSqlStr("30039-0"): Des = "ALIQUOTA 8.80 %": Icms = 8.8: GoTo 500
                    If TblConsProd("Tipo") = "4" Then Produto = MSqlStr("30040-3"): Des = "ALIQUOTA 4.00 %": Icms = 4: GoTo 500
                    If TblConsProd("Tipo") = "39" Then Produto = MSqlStr("30041-1"): Des = "ALIQUOTA 39.00 %": Icms = 39: GoTo 500
                    If TblConsProd("Tipo") = "10.8" Then Produto = MSqlStr("30042-0"): Des = "ALIQUOTA 10.80 %": Icms = 10.8: GoTo 500
                    If TblConsProd("Tipo") = "10" Then Produto = MSqlStr("30043-8"): Des = "ALIQUOTA 10.00 %": Icms = 10: GoTo 500
                    If TblConsProd("Tipo") = "12.6" Then Produto = MSqlStr("30044-6"): Des = "ALIQUOTA 12.60 %": Icms = 12.6: GoTo 500
                    If TblConsProd("Tipo") = "4.14" Then Produto = MSqlStr("30045-4"): Des = "ALIQUOTA 4.14 %": Icms = 4.14: GoTo 500
                    If TblConsProd("Tipo") = "4.7" Then Produto = MSqlStr("30046-2"): Des = "ALIQUOTA 4.70 %": Icms = 4.7: GoTo 500
                    If TblConsProd("Tipo") = "9.4" Then Produto = MSqlStr("30047-0"): Des = "ALIQUOTA 9.40 %": Icms = 9.4: GoTo 500
                    If TblConsProd("Tipo") = "13.3" Then Produto = MSqlStr("30048-9"): Des = "ALIQUOTA 13.3 %": Icms = 13.3: GoTo 500
                    If TblConsProd("Tipo") = "19.5" Then Produto = MSqlStr("30049-7"): Des = "ALIQUOTA 19.5 %": Icms = 19.5: GoTo 500
                    If TblConsProd("Tipo") = "5.5" Then Produto = MSqlStr("30050-0"): Des = "ALIQUOTA 5.5 %": Icms = 17.5: GoTo 500
                    If TblConsProd("Tipo") = "4.2" Then Produto = MSqlStr("30051-9"): Des = "ALIQUOTA 4.2 %": Icms = 4.2: GoTo 500
                    If TblConsProd("Tipo") = "11.2" Then Produto = MSqlStr("30052-7"): Des = "ALIQUOTA 11.2 %": Icms = 11.2: GoTo 500
                    If TblConsProd("Tipo") = "3.69" Then Produto = MSqlStr("30053-5"): Des = "ALIQUOTA 3.69 %": Icms = 3.69: GoTo 500
                    If TblConsProd("Tipo") = "9.14" Then Produto = MSqlStr("30054-3"): Des = "ALIQUOTA 9.14 %": Icms = 9.14: GoTo 500
                    If TblConsProd("Tipo") = "0.95" Then Produto = MSqlStr("30055-1"): Des = "ALIQUOTA 0.95 %": Icms = 0.98: GoTo 500
                    If TblConsProd("Tipo") = "2.72" Then Produto = MSqlStr("30056-0"): Des = "ALIQUOTA 2.72 %": Icms = 2.72: GoTo 500
                    If TblConsProd("Tipo") = "3.68" Then Produto = MSqlStr("30057-8"): Des = "ALIQUOTA 3.68 %": Icms = 3.68: GoTo 500
                    If TblConsProd("Tipo") = "10.5" Then Produto = MSqlStr("30058-6"): Des = "ALIQUOTA 10.50 %": Icms = 10.5: GoTo 500
                    If TblConsProd("Tipo") = "3.74" Then Produto = MSqlStr("30059-4"): Des = "ALIQUOTA 3.74 %": Icms = 3.74: GoTo 500
                    If TblConsProd("Tipo") = "3.87" Then Produto = MSqlStr("30060-8"): Des = "ALIQUOTA 3.87 %": Icms = 3.87: GoTo 500
                    If TblConsProd("Tipo") = "2.62" Then Produto = MSqlStr("30061-6"): Des = "ALIQUOTA 2.62 %": Icms = 2.62: GoTo 500
                    If TblConsProd("Tipo") = "4.01" Then Produto = MSqlStr("30062-4"): Des = "ALIQUOTA 4.01 %": Icms = 4.01: GoTo 500
                    If TblConsProd("Tipo") = "2.00" Then Produto = MSqlStr("30063-2"): Des = "ALIQUOTA 2.00 %": Icms = 2#: GoTo 500
                    If TblConsProd("Tipo") = "4.40" Then Produto = MSqlStr("30064-0"): Des = "ALIQUOTA 4.40 %": Icms = 4.4: GoTo 500
                    If TblConsProd("Tipo") = "31.00" Then Produto = MSqlStr("30065-9"): Des = "ALIQUOTA 31.00 %": Icms = 31#: GoTo 500
                    If TblConsProd("Tipo") = "30.76" Then Produto = MSqlStr("30066-7"): Des = "ALIQUOTA 30.76 %": Icms = 30.76: GoTo 500
                    If TblConsProd("Tipo") = "13.33" Then Produto = MSqlStr("30067-5"): Des = "ALIQUOTA 13.33 %": Icms = 13.33: GoTo 500
                    If TblConsProd("Tipo") = "25.62" Then Produto = MSqlStr("30068-3"): Des = "ALIQUOTA 25.62 %": Icms = 25.62: GoTo 500
                    If TblConsProd("Tipo") = "11.70" Then Produto = MSqlStr("30069-1"): Des = "ALIQUOTA 11.70 %": Icms = 11.7: GoTo 500
                    If TblConsProd("Tipo") = "1.43" Then Produto = MSqlStr("30070-5"): Des = "ALIQUOTA 1.43 %": Icms = 1.43: GoTo 500
                    If TblConsProd("Tipo") = "30.00" Then Produto = MSqlStr("30071-3"): Des = "ALIQUOTA 30.00 %": Icms = 30: GoTo 500
                    If TblConsProd("Tipo") = "4.51" Then Produto = MSqlStr("30072-1"): Des = "ALIQUOTA 4.51 %": Icms = 4.51: GoTo 500
                    If TblConsProd("Tipo") = "3.98" Then Produto = MSqlStr("30073-0"): Des = "ALIQUOTA 3.98 %": Icms = 3.98: GoTo 500
                    If TblConsProd("Tipo") = "20.50" Then Produto = MSqlStr("30074-8"): Des = "ALIQUOTA 20.50 %": Icms = 20.5: GoTo 500
                    If TblConsProd("Tipo") = "15.00" Then Produto = MSqlStr("30075-6"): Des = "ALIQUOTA 15.00 %": Icms = 15: GoTo 500
                    Me.Hide
                    MsgBox "ALIQUOTA NÃO DEFINIDA : " + MNull(TblConsProd("Tipo")) + Chr(13) + "CHAVE REGISTRO : " + RegFiscal, vbExclamation, "Atenção !!!"
                    Me.Show: DoEvents
                    GoTo 600
500
                    SQL = "SELECT 1 FROM VENDAECFITEM WHERE REGISTRO = " + MSqlStr(Registro) + Chr(13)
                    SQL = SQL + "AND PRODUTO = " + Produto
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        SQL = " INSERT INTO" + Chr(13)
                        SQL = SQL + " VENDAECFITEM (" + Chr(13)
                        SQL = SQL + "                  REGISTRO," + Chr(13)
                        SQL = SQL + "                  SEQUENCIA," + Chr(13)
                        SQL = SQL + "                  PRODUTO," + Chr(13)
                        SQL = SQL + "                  QUANTIDADE," + Chr(13)
                        SQL = SQL + "                  UNITARIO," + Chr(13)
                        SQL = SQL + "                  ICMS," + Chr(13)
                        SQL = SQL + "                  DESCONTO," + Chr(13)
                        SQL = SQL + "                  BASEICMS," + Chr(13)
                        SQL = SQL + "                  REDUCAO," + Chr(13)
                        SQL = SQL + "                  CUSTO," + Chr(13)
                        SQL = SQL + "                  NOME," + Chr(13)
                        SQL = SQL + "                  UNIDADE," + Chr(13)
                        SQL = SQL + "                  TOTAL," + Chr(13)
                        SQL = SQL + "                  PISBASE," + Chr(13)
                        SQL = SQL + "                  PIS," + Chr(13)
                        SQL = SQL + "                  COFINSBASE," + Chr(13)
                        SQL = SQL + "                  COFINS," + Chr(13)
                        SQL = SQL + "                  DECRETO)" + Chr(13)
                        SQL = SQL + " VALUES(" + Chr(13)
                        SQL = SQL + " " + MSqlStr(Registro) + " ," + Chr(13)                                                                                'REGISTRO
                        SQL = SQL + " '00'," + Chr(13) 'SEQUENCIA
                        SQL = SQL + " " + Produto + "," + Chr(13)
                        SQL = SQL + MSqlNum("1") + "," + Chr(13)                                                                                            'QUANTIDADE
                        SQL = SQL + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                                           'UNITARIO
                        SQL = SQL + MSqlNum(Icms) + "," + Chr(13)                                                                                           'ICMS
                        SQL = SQL + MSqlNum(TblConsProd("Desconto")) + "," + Chr(13)                                                                        'DESCONTO
                        SQL = SQL + MSqlNum(TblConsProd("BaseIcms")) + "," + Chr(13)                                                                        'BASEICMS
                        SQL = SQL + MSqlNum(TblConsProd("Reducao")) + "," + Chr(13)                                                                         'REDUCAO
                        SQL = SQL + MSqlNum(TblConsProd("Custo")) + "," + Chr(13)                                                                           'CUSTO
                        SQL = SQL + MSqlStr(Des) + "," + Chr(13)                                                                                            'NOME
                        SQL = SQL + MSqlStr("UN") + "," + Chr(13)                                                                                           'UNIDADE
                        SQL = SQL + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                                           'TOTAL
                        SQL = SQL + MSqlNum(TblConsProd("PisBase")) + "," + Chr(13)                                                                         'PISBASE
                        SQL = SQL + MSqlNum(TblConsProd("Pis")) + "," + Chr(13)                                                                             'PIS
                        SQL = SQL + MSqlNum(TblConsProd("CofinsBase")) + "," + Chr(13)                                                                      'COFINSBASE
                        SQL = SQL + MSqlNum(TblConsProd("Cofins")) + "," + Chr(13)                                                                          'COFINS
                        SQL = SQL + MSqlNum(TblConsProd("Decreto")) + ")" + Chr(13)                                                                         'DECRETO
                        AbreTabela.SqlSELECT (SQL)
                    Else
                        SQL = "UPDATE VENDAECFITEM SET "
                        SQL = SQL + "DESCONTO = DESCONTO + " + MSqlNum(TblConsProd("Desconto")) + "," + Chr(13)                                              'DESCONTO
                        SQL = SQL + "BASEICMS = BASEICMS + " + MSqlNum(TblConsProd("BaseIcms")) + "," + Chr(13)                                              'BASEICMS
                        SQL = SQL + "Reducao = Reducao +" + MSqlNum(TblConsProd("Reducao")) + "," + Chr(13)                                                  'REDUCAO
                        SQL = SQL + "Custo = Custo +" + MSqlNum(TblConsProd("Custo")) + "," + Chr(13)                                                        'CUSTO
                        SQL = SQL + "Total = Total +" + MSqlNum(TblConsProd("Total")) + "," + Chr(13)                                                        'TOTAL
                        SQL = SQL + "PisBase = PisBase +" + MSqlNum(TblConsProd("PisBase")) + "," + Chr(13)                                                  'PISBASE
                        SQL = SQL + "Pis = Pis + " + MSqlNum(TblConsProd("Pis")) + "," + Chr(13)                                                             'PIS
                        SQL = SQL + "CofinsBase = CofinsBase +" + MSqlNum(TblConsProd("CofinsBase")) + "," + Chr(13)                                         'COFINSBASE
                        SQL = SQL + "Cofins = Cofins +" + MSqlNum(TblConsProd("Cofins")) + "," + Chr(13)                                                          'COFINS
                        SQL = SQL + "Unitario = Unitario +" + MSqlNum(TblConsProd("Unitario")) + Chr(13)                                                           'UNITARIO
                        SQL = SQL + "WHERE PRODUTO = " + AspTip + "30000-4" + AspTip
                        SQL = SQL + "AND REGISTRO = " + MSqlStr(Registro) + Chr(13)
                        AbreTabela.SqlSELECT (SQL)
                    End If
600
                End If
                TblConsProd.MoveNext
            Wend
        End If
        Set TblConsProd = Nothing
       '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFPROD (" + Chr(13)
        SQL = SQL + "                  REGISTRO," + Chr(13)
        SQL = SQL + "                  PRODUTO," + Chr(13)
        SQL = SQL + "                  QUANTIDADE," + Chr(13)
        SQL = SQL + "                  UNITARIO," + Chr(13)
        SQL = SQL + "                  TOTAL)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "AS REGISTRO," + Chr(13)
        SQL = SQL + " DECODE (V.CODIGO,9999999,'00000-0',P.Codigo) AS PRODUTO," + Chr(13)
        SQL = SQL + " NVL(SUM(V.QUANTIDADE),0) AS QUANTIDADE," + Chr(13)
        SQL = SQL + " NVL(SUM(V.QUANTIDADE * UNITARIO) / SUM(QUANTIDADE),0) AS UNITARIO," + Chr(13)
        SQL = SQL + " NVL(SUM(V.TOTAL),0) AS TOTAL"
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + " V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " DECODE (V.CODIGO,9999999,'00000-0',P.Codigo)"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        '********************************************* VENDAECFCUPOM ************************************************************
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFCUPOM (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  CUPOM," + Chr(13)
        SQL = SQL + "                  SITUACAO," + Chr(13)
        SQL = SQL + "                  CPFCNPJ," + Chr(13)
        SQL = SQL + "                  Total," + Chr(13)
        SQL = SQL + "                  ACRESCIMO," + Chr(13)
        SQL = SQL + "                  DESCONTO," + Chr(13)
        SQL = SQL + "                  CANCELADOS)" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS REGISTRO," + Chr(13)
        SQL = SQL + " CUPOM," + Chr(13)
        SQL = SQL + " DECODE(SITUACAO,'P','00',SITUACAO)," + Chr(13)
        'SQL = SQL + " NULL," + Chr(13)
        SQL = SQL + " NULL," + Chr(13)                                 'CNPJCPF DA NOTA FISCAL PAULISTA AINDA NÃO TEM ESTA INFORMAÇÃO
        SQL = SQL + " NVL(SUM(TOTAL),0) AS TOTAL," + Chr(13)
        SQL = SQL + " NVL(SUM(ACRESCIMO),0) AS ACRESCIMO," + Chr(13)
        SQL = SQL + " NVL(SUM(DESCONTO),0) AS DESCONTO," + Chr(13)
        SQL = SQL + " NVL(SUM(CANCELAMENTO),0) AS CANCELADOS" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " CUPOM,SITUACAO"
        'SQL = SQL + " ChaveRegistro"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " VENDAECFCUPOMITEM (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  CUPOM," + Chr(13)
        SQL = SQL + "                  SEQUENCIA," + Chr(13)
        SQL = SQL + "                  PRODUTO," + Chr(13)
        SQL = SQL + "                  QUANTIDADE," + Chr(13)
        SQL = SQL + "                  QUANTCANCEL," + Chr(13)
        SQL = SQL + "                  UNIDADE," + Chr(13)
        SQL = SQL + "                  TOTAL," + Chr(13)
        SQL = SQL + "                  ACRESCIMO," + Chr(13)
        SQL = SQL + "                  DESCONTO," + Chr(13)
        SQL = SQL + "                  CANCELADOS," + Chr(13)
        SQL = SQL + "                  ALIQUOTA," + Chr(13)
        SQL = SQL + "                  VALORICMS," + Chr(13)
        SQL = SQL + "                  CST," + Chr(13)
        SQL = SQL + "                  CFOP," + Chr(13)
        SQL = SQL + "                  CSTPIS," + Chr(13)
        SQL = SQL + "                  CSTCOFINS," + Chr(13)
        SQL = SQL + "                  PISBASE," + Chr(13)
        SQL = SQL + "                  PIS," + Chr(13)
        SQL = SQL + "                  COFINSBASE," + Chr(13)
        SQL = SQL + "                  COFINS," + Chr(13)
        SQL = SQL + "                  AliquotaPis," + Chr(13)
        SQL = SQL + "                  AliquotaCofins" + Chr(13)
        SQL = SQL + "                  )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + " AS REGISTRO," + Chr(13)
        SQL = SQL + " V.CUPOM," + Chr(13)
        SQL = SQL + " TRIM(TO_CHAR(V.SEQUENCIA,'0000'))," + Chr(13)
        SQL = SQL + " REPLACE(TRIM(TO_CHAR(V.CODIGO/10,'00000.0')),'.','-') AS PRODUTO," + Chr(13)
        SQL = SQL + " V.QUANTIDADE," + Chr(13)
        SQL = SQL + " " + MSqlStr("0") + "," + Chr(13)
        SQL = SQL + " V.EMBALAGEM," + Chr(13)
        SQL = SQL + " V.TOTAL," + Chr(13)
        SQL = SQL + " V.ACRESCIMO," + Chr(13)
        SQL = SQL + " V.DESCONTO," + Chr(13)
        SQL = SQL + " V.CANCELAMENTO, " + Chr(13)
        SQL = SQL + " V.ICMS, " + Chr(13)
        SQL = SQL + " V.VALORICMS, " + Chr(13)
        SQL = SQL + " V.CSTICMS," + Chr(13)
        SQL = SQL + " V.CFOP," + Chr(13)
        SQL = SQL + " V.CSTPIS," + Chr(13)
        SQL = SQL + " V.CSTCOFINS," + Chr(13)
        SQL = SQL + " V.PISBASE," + Chr(13)
        SQL = SQL + " V.PIS," + Chr(13)
        SQL = SQL + " V.COFINSBASE," + Chr(13)
        SQL = SQL + " V.COFINS," + Chr(13)
        SQL = SQL + " V.AliqPis," + Chr(13)                                                                     'ALIQUOTAPIS
        SQL = SQL + " V.AliqCofins" + Chr(13)                                                                   'ALIQUOTACOFINS
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_VENDASECF_PRODUTOS" + Link + " V,CadProduto P " + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
        SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
1000
        TblConsVendaEcf.MoveNext
    Wend
    Set TblConsVendaEcf = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Mips()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Sistema = "Mips"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Then
        SQL = " DELETE EstGemsFiscais " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGemsDesc " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM EstGems " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    AND   TipoGems IN ('3','4')" + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE EstGems " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        SQL = SQL + " AND   TipoGems IN ('3','4')" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
        EmpCod = TblWorkEmp("Empresa")
            '****************************************************************************************************************************
'            If LogLivro = False Then
'                If RegistroPadrao = True Then
'                   SQL = " SELECT Registro " + Chr(13)
'                   SQL = SQL + " FROM ( " + Chr(13)
'                   SQL = SQL + "  SELECT " + MSqlStr(EmpCod) + "||Registro AS Registro FROM RegistroPadrao" + Chr(13)
'                   SQL = SQL + "  MINUS" + Chr(13)
'                   SQL = SQL + "  SELECT Registro FROM EstGems WHERE Empresa = " + MSqlStr(EmpCod) + Chr(13)
'                   SQL = SQL + "  )" + Chr(13)
'                   SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
'                   Set TblEstGems = AbreTabela.SqlSELECT(SQL)
'                   Registro = TblEstGems("Registro")
'                   Set TblEstGems = Nothing
'                Else
'                    SQL = "SELECT Max(Registro) AS Registro FROM EstGems"
'                    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpCod)
'                    Set TblCons = AbreTabela.SqlSELECT(SQL)
'                    If IsNull(TblCons("Registro")) Then
'                        Registro = EmpCod + "000001"
'                    Else
'                        Registro = CStr(Val(TblCons("Registro")) + 1)
'                    End If
'                    Set TblCons = Nothing
'                End If
'            Else
                SQL = " SELECT " + UsuarioOracle + ".EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
                Set TblEstGems = AbreTabela.SqlSELECT(SQL)
                Registro = EmpCod + PFormat(TblEstGems("Reg"), "######")
                Set TblEstGems = Nothing
'            End If
              '************************************************************************************************************************
                Registro = PFormat(Registro, "########")
                '************************************************************************************************************************
     '****************************************************************************************************************************
    SQL = " SELECT ChaveRegistro,Data,Sum(Total)as Total,Loja,Entrada_Saida,Documento,TipoMovimentacao,Observacao FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
    SQL = SQL + " WHERE Loja  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Total > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   (Entrada_Saida,ChaveRegistro)" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT SUBSTR(RegFiscal,1,1) AS TipoNota,SUBSTR(RegFiscal,3) AS ChaveRegistro FROM EstGems " + Chr(13)
    SQL = SQL + "                                      WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                      AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                      AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
   'SQL = SQL + " AND   TipoNota = " + MSqlStr("E") + Chr(13)                       '>>>>>>>>>>>>>>>>>>>> PARA TESTE
   'SQL = SQL + " AND   ChaveRegistro = " + MSqlNum(337916) + Chr(13)               '>>>>>>>>>>>>>>>>>>>> PARA TESTE
    SQL = SQL + " GROUP BY ChaveRegistro,Data,Loja,Entrada_Saida,Documento,TipoMovimentacao,Observacao"
    SQL = SQL + " ORDER BY Data,ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsEstgems = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsEstgems.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "########")
        '************************************************************************************************************************
        '********************************************* CADASTRO 1 ***************************************************************
        '************************************************************************************************************************
        Data = TblConsEstgems("Data")
        Prazo = "0"
        Empresa = PFormat(TblConsEstgems("Loja"), "##")
        '************************************************************************************************************************
        CfopTrOk = False
        CfopTr = "000"
        If TblConsEstgems("Entrada_Saida") = "S" Then CfopTrOk = False
        If TblConsEstgems("Entrada_Saida") = "E" Then CfopTrOk = True
        '************************************************************************************************************************
        If CfopTrOk = False Then
            TipoGems = "4"
            EmpresaEntrada = ""
            EmpresaSaida = PFormat(TblConsEstgems("Loja"), "##")
            '********************************************************************************************************************
        Else
            TipoGems = "3"
            EmpresaEntrada = PFormat(TblConsEstgems("Loja"), "##")
            EmpresaSaida = ""
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        Locais = "00000"
        Pedido = ""
        ConferidoOk = "X"
        UsuarioCadastro = UsuarioOracle
        EtiquetaOk = "X"
        EstoqueOk = "X"
        EstoqueFiscalOk = ""
        PagarOk = "X"
        ReceberOk = "X"
        '************************************************************************************************************************
        '********************************************* CONTABIL 2 ***************************************************************
        '************************************************************************************************************************
        Documento = PFormat(TblConsEstgems("Documento"), "######")
        DocumentoSerie = "00"
        DocumentoEspecie = "RQ"
        DocumentoData = TblConsEstgems("Data")
        DocumentoEmitente = PFormat(TblConsEstgems("Loja"), "{#####-#}")
        '****************************************************************************************************************************
        SQL = " SELECT CnpjCpf FROM CadFornecedor" + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(DocumentoEmitente)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            DocumentoCnpjCpf = TblCons("CnpjCpf")
        Else
            DocumentoCnpjCpf = 0
        End If
        Set TblCons = Nothing
        '****************************************************************************************************************************
        TipoMovimento = PFormat(TblConsEstgems("TipoMovimentacao"), "###")
        TipoMovimentoPg = TipoMovimento
        CF = "0000000"
        Cfop = "0000"
        Ipi = 0
        Icms = 0
        IcmsDevido = 0
        '****************************************************************************************************************************
        SegFrete = 0
        DespAces = 0
        DespDiversas = 0
        Desconto = 0
        DescontoProduto = 0
        PautaFiscal = 0
        AReceber = 0
        BaseIpi = 0
        BaseIcms = 0
        ValorContabil = 0
        ValorTotal = MVal(TblConsEstgems("Total"))
        Observacao = "INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + TblConsEstgems("Entrada_Saida") + PFormat(TblConsEstgems("ChaveRegistro"), "#########") + " " + Trim(TblConsEstgems("Observacao"))
        ContabilCalcular = ""
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        FreteItem = ""
        FreteNota = ""
        AliquotaFrete = 0
        DespAcesItem = ""
        DespAcesAliquota = 0
        DescontoItem = ""
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        Aplicacao = ""
        CCustoRat = "00000"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        PagarCalcular = ""
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        FiscaisCalcular = ""
        GnreValor = 0
        GnreData = ""
        GareValor = 0
        GareNaoCalc = ""
        '****************************************************************************************************************************
        RegFiscal = TblConsEstgems("Entrada_Saida") + PFormat(TblConsEstgems("ChaveRegistro"), "#########")
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        '****************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        '****************************************************************************************************************************
        '********************************************* CADASTRO 1 *******************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A1024"
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Local": CpoTxt(NCpo) = Locais: CpoMas(NCpo) = "#####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "A329"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "EtiquetaOk": CpoTxt(NCpo) = EtiquetaOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueFiscalOk": CpoTxt(NCpo) = EstoqueFiscalOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarOk": CpoTxt(NCpo) = PagarOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "ReceberOk": CpoTxt(NCpo) = ReceberOk: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* CONTABIL 2 *******************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Documento: CpoMas(NCpo) = "######": DocPos = NCpo
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoCnpjCpf": CpoTxt(NCpo) = DocumentoCnpjCpf: CpoMas(NCpo) = "A18"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimentoPg": CpoTxt(NCpo) = TipoMovimentoPg: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cf": CpoTxt(NCpo) = CF: CpoMas(NCpo) = "#######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsDevido": CpoTxt(NCpo) = IcmsDevido: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsSt": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAces": CpoTxt(NCpo) = DespAces: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespDiversas": CpoTxt(NCpo) = DespDiversas: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoProduto": CpoTxt(NCpo) = DescontoProduto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "PautaFiscal": CpoTxt(NCpo) = PautaFiscal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "AReceber": CpoTxt(NCpo) = AReceber: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = ContabilCalcular: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* PRODUTO **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteNota": CpoTxt(NCpo) = FreteNota: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesItem": CpoTxt(NCpo) = DespAcesItem: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DespAcesAliquota": CpoTxt(NCpo) = DespAcesAliquota: CpoMas(NCpo) = "9#"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* APLICACAO ********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
        NCpo = NCpo + 1: Cpo(NCpo) = "CCustoRat": CpoTxt(NCpo) = CCustoRat: CpoMas(NCpo) = "#####"
        '****************************************************************************************************************************
        '********************************************* PAGAR ************************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "PagarCalcular": CpoTxt(NCpo) = PagarCalcular: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        '********************************************* FISCAIS **********************************************************************
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = FiscaisCalcular: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreValor": CpoTxt(NCpo) = GnreValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GnreData": CpoTxt(NCpo) = GnreData: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareValor": CpoTxt(NCpo) = GareValor: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "GareNaoCalc": CpoTxt(NCpo) = GareNaoCalc: CpoMas(NCpo) = "A1"
        '****************************************************************************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "A10"
        '****************************************************************************************************************************
        SQL = "INSERT INTO EstGems(" + Chr(13)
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
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " ESTGEMSFISCAIS (" + Chr(13)
        SQL = SQL + "                 REGISTRO," + Chr(13)
        SQL = SQL + "                 ALIQUOTA," + Chr(13)
        SQL = SQL + "                 ICMSBASE," + Chr(13)
        SQL = SQL + "                 ICMSST," + Chr(13)
        SQL = SQL + "                 ICMSIsento," + Chr(13)
        SQL = SQL + "                 ICMSOutras," + Chr(13)
        SQL = SQL + "                 IPIBASE," + Chr(13)
        SQL = SQL + "                 IPIIsento," + Chr(13)
        SQL = SQL + "                 IPIOutras," + Chr(13)
        SQL = SQL + "                 IPICREDITO," + Chr(13)
        SQL = SQL + "                 TipoMovimento," + Chr(13)
        SQL = SQL + "                 IPIImposto," + Chr(13)
        SQL = SQL + "                 ICMSImposto," + Chr(13)
        SQL = SQL + "                 PISBASE," + Chr(13)
        SQL = SQL + "                 PIS," + Chr(13)
        SQL = SQL + "                 COFINSBASE," + Chr(13)
        SQL = SQL + "                 COFINS" + Chr(13)
        SQL = SQL + "                )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " " + MSqlStr(TipoMovimento) + "," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + Chr(13)
        SQL = SQL + " WHERE ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   Entrada_Saida =  " + MSqlStr(TblConsEstgems("Entrada_Saida")) + Chr(13)
        SQL = SQL + " GROUP BY " + MSqlStr(Registro) + "," + MSqlStr(TipoMovimento)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        PerSegFrete = 0
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " ESTGEMSITEM (" + Chr(13)
        SQL = SQL + "               REGISTRO," + Chr(13)
        SQL = SQL + "               PRODUTO," + Chr(13)
        SQL = SQL + "               QUANTIDADE," + Chr(13)
        SQL = SQL + "               UNITARIO," + Chr(13)
        SQL = SQL + "               IPI," + Chr(13)
        SQL = SQL + "               ICMS," + Chr(13)
        SQL = SQL + "               SegFrete," + Chr(13)
        SQL = SQL + "               DESCONTO," + Chr(13)
        SQL = SQL + "               BASEIPI," + Chr(13)
        SQL = SQL + "               BASEICMS," + Chr(13)
        SQL = SQL + "               REDUCAO," + Chr(13)
        SQL = SQL + "               CUSTO," + Chr(13)
        SQL = SQL + "               ETIQUETA," + Chr(13)
        SQL = SQL + "               ESTOQUE," + Chr(13)
        SQL = SQL + "               DESPACES," + Chr(13)
        SQL = SQL + "               EMBALAGEM," + Chr(13)
        SQL = SQL + "               SEQUENCIA," + Chr(13)
        SQL = SQL + "               TOTAL," + Chr(13)
        SQL = SQL + "               DESCONTORAT," + Chr(13)
        SQL = SQL + "               DESCONTOPER," + Chr(13)
        SQL = SQL + "               PISBASE," + Chr(13)
        SQL = SQL + "               PIS," + Chr(13)
        SQL = SQL + "               COFINSBASE," + Chr(13)
        SQL = SQL + "               COFINS," + Chr(13)
        SQL = SQL + "               DECRETO," + Chr(13)
        SQL = SQL + "               BASEICMSST," + Chr(13)
        SQL = SQL + "               VALORICMSST" + Chr(13)
        SQL = SQL + "              )" + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " P.Codigo," + Chr(13)
        SQL = SQL + " SUM(V.QUANTIDADE)," + Chr(13)
        SQL = SQL + " SUM(V.TOTAL)/SUM(V.QUANTIDADE)," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " SUM(V.TOTAL) *" + MSqlNum(PerSegFrete) + "," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " SUM(V.TOTAL)," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " '0000'," + Chr(13)
        SQL = SQL + " 0.00," + Chr(13)
        SQL = SQL + " 0.00" + Chr(13)
        SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_ESTOQUE_MIP" + Link + " V,CadProduto P" + Chr(13)
        SQL = SQL + " WHERE V.ChaveRegistro =  " + MSqlNum(TblConsEstgems("ChaveRegistro")) + Chr(13)
        SQL = SQL + " AND   TO_CHAR(V.Produto) = P.Referencia" + Chr(13)
        SQL = SQL + " AND   V.Entrada_Saida =  " + MSqlStr(TblConsEstgems("Entrada_Saida"))
        SQL = SQL + " AND   V.QUANTIDADE <> 0" + Chr(13)
        SQL = SQL + " GROUP BY P.Codigo"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
1000
        TblConsEstgems.MoveNext
    Wend
    Set TblConsEstgems = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Cartao()
    '****************************************************************************************************************************
    Sistema = "Cartão"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Then
        SQL = " DELETE CCCCartao " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM CCCCartao " + Chr(13)
        SQL = SQL + "                    WHERE Loja = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM CCCCartao"
    'SQL = SQL + " WHERE Loja = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsCartao = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblConsCartao("Registro")) Then
        Registro = "000000"
    Else
        Registro = CStr(Val(TblConsCartao("Registro")))
    End If
    Set TblConsCartao = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Chave FROM " + CaminhoSistemaTerceiros + ".VI_SL_Cartao" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Valor > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Chave" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT Chave FROM CCCCartao " + Chr(13)
    SQL = SQL + "                                      WHERE Loja = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                      AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_CARTAO" + Link + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   Valor > " + MSqlNum(0) + Chr(13)
    SQL = SQL + " AND   Chave" + Chr(13)
    SQL = SQL + "                              NOT IN (" + Chr(13)
    SQL = SQL + "                                      SELECT Chave FROM CCCCartao " + Chr(13)
    SQL = SQL + "                                      WHERE Loja = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                                      AND   Emissao BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    SQL = SQL + " ORDER BY Emissao,Chave"
    '****************************************************************************************************************************
    Set TblConsCartao = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    While Not (TblConsCartao.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        '*********************************************  C A R T A O  ************************************************************
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "#######")
        Fornecedor = PFormat(MVal(Replace(TblConsCartao("Cod_Part"), "-", "")), "#####-#")
        SQLConsulta = "SELECT Codigo FROM CCCOPERADORA WHERE FORNECEDOR =  " + MSqlStr(Fornecedor)
        Set Operadora = AbreTabela.SqlSELECT(SQLConsulta)
        Chave = TblConsCartao("Chave")
        Loja = PFormat(TblConsCartao("Empresa"), "##")
        Emissao = TblConsCartao("Emissao")
        Vencimento = TblConsCartao("Vencimento")
        Recebimento = TblConsCartao("Pagamento")
        Valor = TblConsCartao("Valor")
        CHECKOUT = PFormat(TblConsCartao("Pdv"), "##")
        Entrada = TblWorkEmp("Data")
        '************************************************************************************************************************
        SQL = "INSERT INTO CCCCARTAO (" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "OPERADORA," + Chr(13)
        SQL = SQL + "Cartao," + Chr(13)
        SQL = SQL + "LOJA," + Chr(13)
        SQL = SQL + "EMISSAO," + Chr(13)
        SQL = SQL + "VENCIMENTO," + Chr(13)
        SQL = SQL + "RECEBIMENTO," + Chr(13)
        SQL = SQL + "Valor," + Chr(13)
        SQL = SQL + "Observacao," + Chr(13)
        SQL = SQL + "CHECKOUT," + Chr(13)
        SQL = SQL + "ENTRADA," + Chr(13)
        SQL = SQL + "LIQUIDO," + Chr(13)
        SQL = SQL + "Taxas," + Chr(13)
        SQL = SQL + "TIPOINCLUSAO)"
        SQL = SQL + "VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlStr(Operadora(0)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Chave) + "," + Chr(13)
        SQL = SQL + MSqlStr(Loja) + "," + Chr(13)
        SQL = SQL + MSqlDat(Emissao) + "," + Chr(13)
        SQL = SQL + MSqlDat(Vencimento) + "," + Chr(13)
        SQL = SQL + MSqlDat(Recebimento) + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(Valor) + AspTip + "," + Chr(13)
        SQL = SQL + MSqlStr("IMPORTADO SISTEMA SUPERUS") + "," + Chr(13)
        SQL = SQL + MSqlStr(CHECKOUT) + "," + Chr(13)
        SQL = SQL + MSqlDat(Entrada) + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(Valor) + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + MSqlNum(0) + AspTip + ","
        SQL = SQL + MSqlStr("I") + Chr(13)
        SQL = SQL + ")"
        '************************************************************************************************************************
        AbreTabela.SqlSELECT (SQL)
        TblConsCartao.MoveNext
    Wend
    Set TblConsCartao = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Inventario()
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As Variant
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Sistema = "Inventario Estoque"
    LblMsn = Sistema: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If ChkLimpar.Value = 1 Then
        SQL = " DELETE LivEstInvItem " + Chr(13)
        SQL = SQL + " WHERE REGISTRO IN (SELECT Registro FROM LivEstInv " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                    AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
        SQL = " DELETE LivEstInv " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin)
        AbreTabela.SqlSELECT (SQL)
    End If
    SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblLivEstInv("Registro")) Then
        Registro = TblWorkEmp("Empresa") + "000000"
    Else
        Registro = CStr(Val(TblLivEstInv("Registro")))
    End If
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(DISTINCT(ChaveRegistro)) AS TOTREG FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlNum(Vinculo_EmpresaLinnerSuperus(TblWorkEmp("Empresa"))) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " GROUP BY ChaveRegistro"
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblLivEstInv.EOF) Then
       TotReg# = TblLivEstInv("TOTREG")
    Else
       TotReg# = 0
    End If
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlNum(Vinculo_EmpresaLinnerSuperus(TblWorkEmp("Empresa"))) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + " AND   TRIM(TO_CHAR(NVL(ChaveRegistro,0),'0000000000'))" + Chr(13)
    SQL = SQL + "                      NOT IN (" + Chr(13)
    SQL = SQL + "                              SELECT RegFiscal FROM LIVESTINV " + Chr(13)
    SQL = SQL + "                              WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                              AND   Data BETWEEN  " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
    SQL = SQL + "                              AND   RegFiscal IS NOT NULL" + Chr(13)
    SQL = SQL + "                              )" + Chr(13)
    SQL = SQL + " ORDER BY ChaveRegistro"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = TotReg#
    Else
        Screen.MousePointer = 0
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Aw = 0
    While Not (TblLivEstInv.EOF)
        If Aw = TotReg# Then GoTo 1000
        RegFiscal = PFormat(TblLivEstInv("ChaveRegistro"), "##########")
        SQL = "SELECT Max(Registro) AS Registro FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND REGFISCAL = " + MSqlStr(RegFiscal) + Chr(13)
        Set TblLivEst = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblLivEst("Registro")) Then
            '************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents: Aw = Aw + 1
            '************************************************************************************************************************
            Registro = PFormat(Registro + 1, "########")
            '************************************************************************************************************************
            '********************************************* CADASTRO 1 ***************************************************************
            '************************************************************************************************************************
            Data = Format(TblLivEstInv("Data"), "DD/MM/YYYY")
            Empresa = PFormat(TblLivEstInv("Empresa"), "##")
            Observacao = " INTEGRAÇÃO SUPERUS CHAVE REGISTRO : " + CStr(TblLivEstInv("ChaveRegistro"))
            'RegFiscal = PFormat(TblLivEstInv("ChaveRegistro"), "##########")
            GemsOk = ""
            '************************************************************************************************************************
            '********************************************* CADASTRO 1 ***************************************************************
            '************************************************************************************************************************
            SQL = "INSERT INTO LivEstInv(" + Chr(13)
            SQL = SQL + "Registro," + Chr(13)
            SQL = SQL + "Data," + Chr(13)
            SQL = SQL + "Empresa," + Chr(13)
            SQL = SQL + "Observacao," + Chr(13)
            SQL = SQL + "RegFiscal," + Chr(13)
            SQL = SQL + "GemsOK)" + Chr(13)
            SQL = SQL + "Values (" + Chr(13)
            SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + MSqlDat(Data) + "," + Chr(13)
            SQL = SQL + MSqlStr(Empresa) + "," + Chr(13)
            SQL = SQL + MSqlStr(Observacao) + "," + Chr(13)
            SQL = SQL + MSqlStr(RegFiscal) + "," + Chr(13)
            SQL = SQL + MSqlStr(GemsOk) + Chr(13)
            SQL = SQL + " )" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************************************
            SQL = " INSERT INTO" + Chr(13)
            SQL = SQL + " LIVESTINVITEM (" + Chr(13)
            SQL = SQL + "                  REGISTRO," + Chr(13)
            SQL = SQL + "                  PRODUTO," + Chr(13)
            SQL = SQL + "                  QUANTIDADE," + Chr(13)
            SQL = SQL + "                  UNITARIO," + Chr(13)
            SQL = SQL + "                  TOTAL" + Chr(13)
            SQL = SQL + "                 )" + Chr(13)
            SQL = SQL + " SELECT" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + " P.Codigo AS Codigo," + Chr(13)
            SQL = SQL + " NVL(SUM(V.QUANTIDADE),0)  AS QUANTIDADE," + Chr(13)
            SQL = SQL + "'',"
            SQL = SQL + " NVL(SUM(V.TOTAL),0)  AS TOTAL" + Chr(13)
            SQL = SQL + " FROM " + CaminhoSistemaTerceiros + ".VI_SL_INVENTARIO" + Link + " V,CadProduto P" + Chr(13)
            SQL = SQL + " WHERE V.ChaveRegistro = " + MSqlNum(RegFiscal) + Chr(13)
            SQL = SQL + " AND   V.Codigo = TO_NUMBER(P.Referencia)" + Chr(13)
            SQL = SQL + " GROUP BY" + Chr(13)
            SQL = SQL + " " + MSqlStr(Registro) + "," + Chr(13)
            SQL = SQL + " P.Codigo"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
            SQL = "UPDATE LIVESTINVITEM" + Chr(13)
            SQL = SQL + "SET UNITARIO = TOTAL / QUANTIDADE" + Chr(13)
            SQL = SQL + "WHERE REGISTRO = " + MSqlNum(Registro) + Chr(13)
            SQL = SQL + "AND QUANTIDADE <> 0"
            AbreTabela.SqlSELECT (SQL)
            '************************************************************************************************************************
        End If
        TblLivEstInv.MoveNext
    Wend
1000
    Set TblLivEstInv = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub

Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    Close
End Sub
