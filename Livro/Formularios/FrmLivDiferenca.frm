VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmLivDiferenca 
   Caption         =   "Verificador de Diferença em Notas Fiscais e ECFs"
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
   Icon            =   "FrmLivDiferenca.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11445
      Begin VB.TextBox TxtDif 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5910
         MaxLength       =   10
         TabIndex        =   9
         Text            =   "0,00"
         Top             =   4400
         Width           =   750
      End
      Begin VB.TextBox TxtInicial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   8130
         MaxLength       =   10
         TabIndex        =   11
         Top             =   4400
         Width           =   1200
      End
      Begin VB.TextBox TxtFinal 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9675
         MaxLength       =   10
         TabIndex        =   13
         Top             =   4400
         Width           =   1200
      End
      Begin VB.CommandButton CmdEdita 
         Height          =   960
         Left            =   3930
         Picture         =   "FrmLivDiferenca.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Editar em Arquivo Texto"
         Top             =   4890
         Width           =   3495
      End
      Begin VB.OptionButton OptDif 
         Caption         =   "Gems"
         Height          =   225
         Index           =   2
         Left            =   2460
         TabIndex        =   7
         Top             =   4400
         Width           =   855
      End
      Begin VB.OptionButton OptDif 
         Caption         =   "Ecfs"
         Height          =   225
         Index           =   1
         Left            =   1770
         TabIndex        =   6
         Top             =   4400
         Width           =   765
      End
      Begin VB.OptionButton OptDif 
         Caption         =   "Notas Fiscais"
         Height          =   225
         Index           =   0
         Left            =   420
         TabIndex        =   5
         Top             =   4400
         Value           =   -1  'True
         Width           =   1365
      End
      Begin Threed.SSCommand CmdCancel 
         Height          =   960
         Left            =   7470
         TabIndex        =   1
         ToolTipText     =   "Sair"
         Top             =   4890
         Width           =   3495
         _Version        =   65536
         _ExtentX        =   6174
         _ExtentY        =   1693
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDiferenca.frx":0614
      End
      Begin Threed.SSCommand CmdOk 
         Height          =   960
         Left            =   390
         TabIndex        =   2
         ToolTipText     =   "Localizar"
         Top             =   4890
         Width           =   3495
         _Version        =   65536
         _ExtentX        =   6174
         _ExtentY        =   1693
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDiferenca.frx":092E
      End
      Begin VB.ListBox ListaDif 
         BackColor       =   &H80000018&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3660
         Left            =   90
         TabIndex        =   4
         Top             =   480
         Width           =   11175
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "DIFERENÇA SUPERIOR A:"
         ForeColor       =   &H000000FF&
         Height          =   210
         Left            =   3870
         TabIndex        =   8
         Top             =   4400
         Width           =   1845
      End
      Begin VB.Label LblCab 
         BackColor       =   &H00800080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "    PRODUTOS         ITENS "
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   200
         Index           =   4
         Left            =   3500
         TabIndex        =   18
         Top             =   300
         Width           =   2500
      End
      Begin VB.Label LblCab 
         BackColor       =   &H00FF0000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "    CONTABIL       FISCAIS     "
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   200
         Index           =   1
         Left            =   990
         TabIndex        =   17
         Top             =   300
         Width           =   2500
      End
      Begin VB.Label LblCab 
         BackColor       =   &H00008000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "   BASE ICMS       FISCAIS      "
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   200
         Index           =   2
         Left            =   5950
         TabIndex        =   16
         Top             =   300
         Width           =   2500
      End
      Begin VB.Label LblCab 
         BackColor       =   &H000000C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "         ICMS       FISCAIS  "
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   200
         Index           =   3
         Left            =   8450
         TabIndex        =   15
         Top             =   300
         Width           =   2820
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Periodo :"
         Height          =   210
         Left            =   7470
         TabIndex        =   10
         Top             =   4400
         Width           =   630
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   9435
         TabIndex        =   12
         Top             =   4400
         Width           =   120
      End
      Begin VB.Label LblCab 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " REGISTRO"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   200
         Index           =   0
         Left            =   90
         TabIndex        =   14
         Top             =   300
         Width           =   900
      End
   End
End
Attribute VB_Name = "FrmLivDiferenca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    TxtInicial = MDataPri(TblWorkEmp("Data"))
    TxtFinal = MDataUlt(TblWorkEmp("Data"))
    CmdEdita.Enabled = False
End Sub
Private Sub OptDif_Click(Index As Integer)
    CmdEdita.Enabled = False
    ListaDif.Clear
End Sub
Private Sub TxtInicial_GotFocus()
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
    TxtInicial.BackColor = &H80000016
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtInicial_LostFocus()
    TxtInicial.BackColor = &H80000005
    If Len(TxtInicial) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
        CmdEdita.Enabled = False
        ListaDif.Clear
    End If
End Sub
Private Sub TxtDif_GotFocus()
    TxtDif.SelStart = 0
    TxtDif.SelLength = Len(TxtDif)
    TxtDif.BackColor = &H80000016
End Sub
Private Sub TxtDif_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDif_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDif_LostFocus()
    TxtDif.BackColor = &H80000005
    MascTip = "9999#,##": MascCpo = TxtDif: Mascara: TxtDif = MascRet
End Sub
Private Sub TxtFinal_GotFocus()
    TxtFinal.SelStart = 0
    TxtFinal.SelLength = Len(TxtFinal)
    TxtFinal.BackColor = &H80000016
End Sub
Private Sub TxtFinal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFinal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtFinal_LostFocus()
    TxtFinal.BackColor = &H80000005
    If Len(TxtFinal) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtFinal: Mascara: TxtFinal = MascRet
        CmdEdita.Enabled = False
        ListaDif.Clear
    End If
End Sub
Private Sub CmdOk_Click()
    Screen.MousePointer = vbHourglass
    ListaDif.Clear
    '******************************************************************************************************************
    Cab = "REGISTRO       CONTABIL      FISCAIS        PRODUTOS       ITENS     BASE ICMS       FISCAIS          ICMS       FISCAIS       DOCUMENTO     DATA    "
    Cab1 = "            ########################    ########################    ########################    ########################  "
    '******************************************************************************************************************
    If OptDif(0).Value = True Then
        SQL = " SELECT * " + Chr(13)
        SQL = SQL + "    FROM (" + Chr(13)
        SQL = SQL + "          SELECT Registro," + Chr(13)
        SQL = SQL + "          SUM(Contabil) AS Contabil," + Chr(13)
        SQL = SQL + "          SUM(ContabilFiscal) AS ContabilFiscal," + Chr(13)
        SQL = SQL + "          SUM(VrProdutos) AS VrProdutos," + Chr(13)
        SQL = SQL + "          SUM(VrItems) AS VrItems," + Chr(13)
        SQL = SQL + "          SUM(BaseIcms) AS  BaseIcms," + Chr(13)
        SQL = SQL + "          SUM(BaseIcmsFiscais) AS  BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "          SUM(Icms) AS  Icms," + Chr(13)
        SQL = SQL + "          SUM(IcmsFiscais) AS IcmsFiscais" + Chr(13)
        SQL = SQL + "          FROM (" + Chr(13)
        SQL = SQL + "                SELECT P.Registro AS Registro," + Chr(13)
        SQL = SQL + "                P.ValorContabil AS Contabil," + Chr(13)
        SQL = SQL + "                0 AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                P.BaseIcms AS BaseIcms," + Chr(13)
        SQL = SQL + "                0 AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                P.Icms AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM VendaPedido P" + Chr(13)
        SQL = SQL + "                WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.DataPedido BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                AND P.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT F.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                SUM(F.IcmsBase + F.IcmsST + F.IcmsIsento + F.IcmsOutras + F.IpiCredito) AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                SUM(F.IcmsBase) AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                SUM(F.IcmsImposto) AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM VendaPedido P,VendaPedidoFiscais F " + Chr(13)
        SQL = SQL + "                WHERE P.Registro = F.Registro" + Chr(13)
        SQL = SQL + "                AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.DataPedido BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                AND P.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "                GROUP BY F.Registro" + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT P.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                0 AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                0 AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                P.ValorContabil AS VrProdutos," + Chr(13)
        SQL = SQL + "                SUM(Total) AS VrItems" + Chr(13)
        SQL = SQL + "                FROM VendaPedido P,VendaPedidoItem I " + Chr(13)
        SQL = SQL + "                WHERE P.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.DataPedido BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                AND P.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "                GROUP BY P.Registro,P.ValorContabil" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + "          GROUP BY Registro" + Chr(13)
        SQL = SQL + "         )" + Chr(13)
        SQL = SQL + " WHERE  ABS(ROUND(Contabil,2) - ROUND(ContabilFiscal,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(BaseIcms,2)- ROUND(BaseIcmsFiscais,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(Icms,2) - ROUND(IcmsFiscais,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(VrProdutos,2) - ROUND(VrItems,2)) > " + MSqlNum(TxtDif)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Open "C:\Linner\LivDiferenca.Txt" For Output As #1
        Print #1, String(Len(Cab), "-")
        Print #1, "DIFERENÇA DOS REGISTROS DE NOTAS Fiscais ENTRE " + TxtInicial + "   A   " + TxtFinal + "      EMPRESA : " + TblWorkEmp("Empresa") + "    DIF.ACIMA DE " + TxtDif
        Print #1, String(Len(Cab), "-")
        Print #1, Cab
        Print #1, Cab1
        Print #1, String(Len(Cab), "-")
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Ms = TblCons("Registro") + " "
                Ms = Ms + PFormat(TblCons("Contabil"), "999999.99#,##") + " "
                Ms = Ms + PFormat(TblCons("ContabilFiscal"), "999999.99#,##") + " "
                Ms = Ms + PFormat(TblCons("VrProdutos"), "999999.99#,##") + " "
                Ms = Ms + PFormat(TblCons("VrItems"), "999999.99#,##") + " "
                Ms = Ms + PFormat(TblCons("BaseIcms"), "999999.99#,##") + " "
                Ms = Ms + PFormat(TblCons("BaseIcmsFiscais"), "999999.99#,##") + " "
                Ms = Ms + PFormat(TblCons("Icms"), "999999.99#,##") + " "
                Ms = Ms + PFormat(TblCons("IcmsFiscais"), "999999.99#,##")
                '******************************************************************************************************************
                SQL = " SELECT Nota AS Documento,DataPedido As Data FROM VendaPedido WHERE Registro = " + MSqlStr(TblCons("Registro"))
                Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                Ms = Ms + "       " + MLeftSt(MNull(TblConsDoc("Documento")), 12) + Format(TblConsDoc("Data"), "DD/MM/YYYY")
                Set TblConsDoc = Nothing
                '******************************************************************************************************************
                ListaDif.AddItem (Ms)
                Print #1, Ms
                TblCons.MoveNext
            Wend
            Print #1, String(Len(Cab), "-")
        End If
        Close #1
    End If
    '******************************************************************************************************************
    If OptDif(1).Value = True Then
        SQL = " SELECT * " + Chr(13)
        SQL = SQL + "    FROM (" + Chr(13)
        SQL = SQL + "          SELECT Registro," + Chr(13)
        SQL = SQL + "          SUM(Contabil) AS Contabil," + Chr(13)
        SQL = SQL + "          SUM(ContabilFiscal) AS ContabilFiscal," + Chr(13)
        SQL = SQL + "          SUM(VrProdutos) AS VrProdutos," + Chr(13)
        SQL = SQL + "          SUM(VrItems) AS VrItems," + Chr(13)
        SQL = SQL + "          SUM(BaseIcms) AS  BaseIcms," + Chr(13)
        SQL = SQL + "          SUM(BaseIcmsFiscais) AS  BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "          SUM(Icms) AS  Icms," + Chr(13)
        SQL = SQL + "          SUM(IcmsFiscais) AS  IcmsFiscais" + Chr(13)
        SQL = SQL + "          FROM (" + Chr(13)
        SQL = SQL + "                SELECT P.Registro AS Registro," + Chr(13)
        SQL = SQL + "                P.ValorContabil AS Contabil," + Chr(13)
        SQL = SQL + "                0 AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                P.BaseIcms AS BaseIcms," + Chr(13)
        SQL = SQL + "                0 AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                P.Icms AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM VendaEcf P" + Chr(13)
        SQL = SQL + "                WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                AND P.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT F.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                SUM(F.IcmsBase + F.IcmsST + F.IcmsIsento + F.IcmsOutras + F.IpiCredito) AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                SUM(F.IcmsBase) AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                SUM(F.IcmsImposto) AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM VendaEcf P,VendaEcfFiscais F " + Chr(13)
        SQL = SQL + "                WHERE P.Registro = F.Registro" + Chr(13)
        SQL = SQL + "                AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                AND P.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "                GROUP BY F.Registro" + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT P.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                Cancelado * -1 AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                0 AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM VendaEcf P" + Chr(13)
        SQL = SQL + "                WHERE P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                AND P.CanceladoOk IS NULL" + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT P.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                0 AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                0 AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                P.ValorContabil + P.Cancelado AS VrProdutos," + Chr(13)
        SQL = SQL + "                SUM(Total) AS VrItems" + Chr(13)
        SQL = SQL + "                FROM VendaEcf P,VendaEcfItem I " + Chr(13)
        SQL = SQL + "                WHERE P.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                GROUP BY P.Registro,P.ValorContabil + P.Cancelado" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + "          GROUP BY Registro" + Chr(13)
        SQL = SQL + "         )" + Chr(13)
        SQL = SQL + " WHERE  ABS(ROUND(Contabil,2) - ROUND(ContabilFiscal,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(BaseIcms,2)- ROUND(BaseIcmsFiscais,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(Icms,2) - ROUND(IcmsFiscais,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(VrProdutos,2) - ROUND(VrItems,2)) > " + MSqlNum(TxtDif)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Open "C:\Linner\LivDiferenca.Txt" For Output As #1
        Print #1, String(Len(Cab), "-")
        Print #1, "DIFERENÇA DOS REGISTROS DE ECFs ENTRE " + TxtInicial + "   A   " + TxtFinal + "               EMPRESA : " + TblWorkEmp("Empresa") + "    DIF.ACIMA DE " + TxtDif
        Print #1, String(Len(Cab), "-")
        Print #1, Cab
        Print #1, Cab1
        Print #1, String(Len(Cab), "-")
        If Not (TblCons.EOF) Then
               TblCons.MoveFirst
                While Not (TblCons.EOF)
                Okk = False
                If Abs(TblCons("Icms") - TblCons("IcmsFiscais")) <= 0.05 Then
                   If TblCons("IcmsFiscais") <> 0 Then
                      PerDif = 1 - (TblCons("Icms") - TblCons("IcmsFiscais")) / TblCons("IcmsFiscais")
                   Else
                      PerDif = 1
                   End If
                   SQL = " UPDATE VendaEcfFiscais SET IcmsImposto = ROUND(IcmsImposto / " + MSqlNum(PerDif) + " , 2)" + Chr(13)
                   SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro"))
                   AbreTabela.SqlSELECT (SQL)
                   If TblCons("Contabil") <> TblCons("ContabilFiscal") Or TblCons("BaseIcms") <> TblCons("BaseIcmsFiscais") Then
                        Ms = TblCons("Registro") + " "
                        Ms = Ms + PFormat(TblCons("Contabil"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("ContabilFiscal"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("VrProdutos"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("VrItems"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("BaseIcms"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("BaseIcmsFiscais"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("Icms"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("IcmsFiscais"), "999999.99#,##")
                        '******************************************************************************************************************
                        SQL = " SELECT Ecf||'-'||Inicial AS Documento,Data FROM VendaEcf WHERE Registro = " + MSqlStr(TblCons("Registro"))
                        Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                        Ms = Ms + "       " + MLeftSt(MNull(TblConsDoc("Documento")), 12) + Format(TblConsDoc("Data"), "DD/MM/YYYY")
                        Set TblConsDoc = Nothing
                        '******************************************************************************************************************

                        ListaDif.AddItem (Ms)
                        Print #1, Ms
                    End If
                Else
                    Ms = TblCons("Registro") + " "
                    Ms = Ms + PFormat(TblCons("Contabil"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("ContabilFiscal"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("VrProdutos"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("VrItems"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("BaseIcms"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("BaseIcmsFiscais"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("Icms"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("IcmsFiscais"), "999999.99#,##")
                    '******************************************************************************************************************
                    SQL = " SELECT Ecf||'-'||Inicial AS Documento,Data FROM VendaEcf WHERE Registro = " + MSqlStr(TblCons("Registro"))
                    Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                    Ms = Ms + "       " + MLeftSt(MNull(TblConsDoc("Documento")), 12) + Format(TblConsDoc("Data"), "DD/MM/YYYY")
                    Set TblConsDoc = Nothing
                    '******************************************************************************************************************
                    ListaDif.AddItem (Ms)
                    Print #1, Ms
                End If
                TblCons.MoveNext
            Wend
            Print #1, String(Len(Cab), "-")
        End If
        Close #1
    End If
    '******************************************************************************************************************
    If OptDif(2).Value = True Then
        SQL = " SELECT * " + Chr(13)
        SQL = SQL + "    FROM (" + Chr(13)
        SQL = SQL + "          SELECT Registro," + Chr(13)
        SQL = SQL + "          SUM(Contabil) AS Contabil," + Chr(13)
        SQL = SQL + "          SUM(ContabilFiscal) AS ContabilFiscal," + Chr(13)
        SQL = SQL + "          SUM(VrProdutos) AS VrProdutos," + Chr(13)
        SQL = SQL + "          SUM(VrItems) AS VrItems," + Chr(13)
        SQL = SQL + "          SUM(BaseIcms) AS  BaseIcms," + Chr(13)
        SQL = SQL + "          SUM(BaseIcmsFiscais) AS  BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "          SUM(Icms) AS  Icms," + Chr(13)
        SQL = SQL + "          SUM(IcmsFiscais) AS  IcmsFiscais" + Chr(13)
        SQL = SQL + "          FROM (" + Chr(13)
        SQL = SQL + "                SELECT EstGems.Registro AS Registro," + Chr(13)
        SQL = SQL + "                EstGems.ValorContabil AS Contabil," + Chr(13)
        SQL = SQL + "                0 AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                EstGems.BaseIcms AS BaseIcms," + Chr(13)
        SQL = SQL + "                0 AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                EstGems.Icms AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM EstGems" + Chr(13)
        SQL = SQL + "                WHERE Registro IN(" + Chr(13)
        SQL = SQL + "                                  SELECT EstGems.Registro" + Chr(13)
        SQL = SQL + "                                  FROM  EstGems,EstGemsFiscais,CadFornecedor,Cep,CadTipoMovimento " + Chr(13)
        SQL = SQL + "                                  WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        SQL = SQL + "                                  AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
        SQL = SQL + "                                  AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                                  AND   EstGemsFiscais.Cfop <" + MSqlStr("5000") + Chr(13)
        SQL = SQL + "                                  AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.DocumentoEspecie NOT IN('CT','RQ','PD')" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + "                                  GROUP BY EstGems.Registro" + Chr(13)
        SQL = SQL + "                                )" + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT EstGemsFiscais.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                SUM(EstGemsFiscais.IcmsBase + EstGemsFiscais.IcmsIsento + EstGemsFiscais.IcmsOutras + EstGemsFiscais.IcmsST + EstGemsFiscais.IpiCredito) AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                SUM(EstGemsFiscais.IcmsBase) AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                SUM(EstGemsFiscais.IcmsImposto) AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM EstGems,EstGemsFiscais" + Chr(13)
        SQL = SQL + "                WHERE EstGems.Registro = EstGemsFiscais.Registro " + Chr(13)
        SQL = SQL + "                AND   EstGemsFiscais.Registro IN(" + Chr(13)
        SQL = SQL + "                                                 SELECT EstGems.Registro" + Chr(13)
        SQL = SQL + "                                                 FROM  EstGems,EstGemsFiscais,CadFornecedor,Cep,CadTipoMovimento " + Chr(13)
        SQL = SQL + "                                                 WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        SQL = SQL + "                                                 AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
        SQL = SQL + "                                                 AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
        SQL = SQL + "                                                 AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + "                                                 AND   EstGems.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                                 AND   EstGems.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                                                 AND   EstGemsFiscais.Cfop <" + MSqlStr("5000") + Chr(13)
        SQL = SQL + "                                                 AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + "                                                 AND   EstGems.DocumentoEspecie NOT IN('CT','RQ','PD')" + Chr(13)
        SQL = SQL + "                                                 AND   EstGems.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + "                                                 GROUP BY EstGems.Registro" + Chr(13)
        SQL = SQL + "                                                )" + Chr(13)
        SQL = SQL + "                GROUP BY EstGemsFiscais.Registro" + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT EstGems.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                BaseIcms - PautaFiscal AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                BaseIcms - PautaFiscal AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS VrProdutos," + Chr(13)
        SQL = SQL + "                0 AS VrItems" + Chr(13)
        SQL = SQL + "                FROM EstGems" + Chr(13)
        SQL = SQL + "                WHERE Registro IN(" + Chr(13)
        SQL = SQL + "                                  SELECT EstGems.Registro" + Chr(13)
        SQL = SQL + "                                  FROM  EstGems,EstGemsFiscais,CadFornecedor,Cep,CadTipoMovimento " + Chr(13)
        SQL = SQL + "                                  WHERE CadFornecedor.Codigo = EstGems.DocumentoEmitente" + Chr(13)
        SQL = SQL + "                                  AND   CadFornecedor.Cep = Cep.Codigo" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Registro = EstGemsFiscais.Registro" + Chr(13)
        SQL = SQL + "                                  AND   EstGemsFiscais.TipoMovimento = CadTipoMovimento.Codigo" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                                  AND   EstGemsFiscais.Cfop <" + MSqlStr("5000") + Chr(13)
        SQL = SQL + "                                  AND   CadTipoMovimento.Cfop BETWEEN 'E000' AND 'E999'" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.DocumentoEspecie NOT IN('CT','RQ','PD')" + Chr(13)
        SQL = SQL + "                                  AND   EstGems.Cfop <> " + MSqlStr("0000") + Chr(13)
        SQL = SQL + "                                  GROUP BY EstGems.Registro" + Chr(13)
        SQL = SQL + "                                )" + Chr(13)
        SQL = SQL + "                AND  PautaFiscal <> 0 " + Chr(13)
        SQL = SQL + "                UNION ALL" + Chr(13)
        SQL = SQL + "                SELECT P.Registro AS Registro," + Chr(13)
        SQL = SQL + "                0 AS Contabil," + Chr(13)
        SQL = SQL + "                0 AS ContabilFiscal," + Chr(13)
        SQL = SQL + "                0 AS BaseIcms," + Chr(13)
        SQL = SQL + "                0 AS BaseIcmsFiscais," + Chr(13)
        SQL = SQL + "                0 AS Icms," + Chr(13)
        SQL = SQL + "                0 AS IcmsFiscais," + Chr(13)
        SQL = SQL + "                P.ValorContabil AS VrProdutos," + Chr(13)
        SQL = SQL + "                SUM(Total) AS VrItems" + Chr(13)
        SQL = SQL + "                FROM EstGems P,EstGemsItem I " + Chr(13)
        SQL = SQL + "                WHERE P.Registro = I.Registro" + Chr(13)
        SQL = SQL + "                AND P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                AND P.Data BETWEEN " + MsqlDat(TxtInicial) + " AND " + MsqlDat(TxtFinal) + Chr(13)
        SQL = SQL + "                GROUP BY P.Registro,P.ValorContabil" + Chr(13)
        SQL = SQL + "               )" + Chr(13)
        SQL = SQL + "          GROUP BY Registro" + Chr(13)
        SQL = SQL + "         )" + Chr(13)
        SQL = SQL + " WHERE  ABS(ROUND(Contabil,2) - ROUND(ContabilFiscal,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(BaseIcms,2)- ROUND(BaseIcmsFiscais,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(Icms,2) - ROUND(IcmsFiscais,2)) > " + MSqlNum(TxtDif) + Chr(13)
        SQL = SQL + " OR     ABS(ROUND(VrProdutos,2) - ROUND(VrItems,2)) > " + MSqlNum(TxtDif)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Open "C:\Linner\LivDiferenca.Txt" For Output As #1
        Print #1, String(Len(Cab), "-")
        Print #1, "DIFERENÇA DOS REGISTROS DE GEMS ENTRE " + TxtInicial + "   A   " + TxtFinal + "               EMPRESA : " + TblWorkEmp("Empresa") + "    DIF.ACIMA DE " + TxtDif
        Print #1, String(Len(Cab), "-")
        Print #1, Cab
        Print #1, Cab1
        Print #1, String(Len(Cab), "-")
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                Okk = False
                If Abs(TblCons("Icms") - TblCons("IcmsFiscais")) <= 0.02 Then
                   SQL = " UPDATE EstGems SET Icms = " + MSqlNum(TblCons("IcmsFiscais")) + Chr(13)
                   SQL = SQL + " WHERE Registro = " + MSqlStr(TblCons("Registro"))
                   AbreTabela.SqlSELECT (SQL)
                   If TblCons("Contabil") <> TblCons("ContabilFiscal") Or TblCons("BaseIcms") <> TblCons("BaseIcmsFiscais") Then
                        Ms = TblCons("Registro") + " "
                        Ms = Ms + PFormat(TblCons("Contabil"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("ContabilFiscal"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("VrProdutos"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("VrItems"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("BaseIcms"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("BaseIcmsFiscais"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("Icms"), "999999.99#,##") + " "
                        Ms = Ms + PFormat(TblCons("IcmsFiscais"), "999999.99#,##")
                        '******************************************************************************************************************
                        SQL = " SELECT Documento,Data FROM EstGems WHERE Registro = " + MSqlStr(TblCons("Registro"))
                        Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                        Ms = Ms + "       " + MLeftSt(MNull(TblConsDoc("Documento")), 12) + Format(TblConsDoc("Data"), "DD/MM/YYYY")
                        Set TblConsDoc = Nothing
                        '******************************************************************************************************************

                        ListaDif.AddItem (Ms)
                        Print #1, Ms
                    End If
                Else
                    Ms = TblCons("Registro") + " "
                    Ms = Ms + PFormat(TblCons("Contabil"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("ContabilFiscal"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("VrProdutos"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("VrItems"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("BaseIcms"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("BaseIcmsFiscais"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("Icms"), "999999.99#,##") + " "
                    Ms = Ms + PFormat(TblCons("IcmsFiscais"), "999999.99#,##")
                    '******************************************************************************************************************
                    SQL = " SELECT Documento,Data FROM EstGems WHERE Registro = " + MSqlStr(TblCons("Registro"))
                    Set TblConsDoc = AbreTabela.SqlSELECT(SQL)
                    Ms = Ms + "       " + MLeftSt(MNull(TblConsDoc("Documento")), 12) + Format(TblConsDoc("Data"), "DD/MM/YYYY")
                    Set TblConsDoc = Nothing
                    '******************************************************************************************************************
                    ListaDif.AddItem (Ms)
                    Print #1, Ms
                End If
                TblCons.MoveNext
            Wend
            Print #1, String(Len(Cab), "-")
        End If
        Close #1
    End If
    '******************************************************************************************************************
    Screen.MousePointer = 0
    CmdEdita.Enabled = True
End Sub

Private Sub CmdEdita_Click()
    CmdEdita.Enabled = False
    RetVal = Shell("NOTEPAD C:\Linner\LivDiferenca.Txt", vbNormalFocus)
End Sub

Private Sub CmdCancel_Click()
    Unload Me
End Sub
