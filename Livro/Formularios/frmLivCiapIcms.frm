VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmLivCiapIcms 
   Caption         =   "Valor do Crédito Apurado de Icms"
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
   Icon            =   "frmLivCiapIcms.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6225
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   11325
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4140
         Left            =   690
         TabIndex        =   3
         Top             =   540
         Width           =   9975
      End
      Begin Threed.SSCommand CmdCancel 
         Height          =   960
         Left            =   7380
         TabIndex        =   1
         ToolTipText     =   "Sair"
         Top             =   5000
         Width           =   3350
         _Version        =   65536
         _ExtentX        =   5900
         _ExtentY        =   1693
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmLivCiapIcms.frx":030A
      End
      Begin Threed.SSCommand CmdOk 
         Height          =   960
         Left            =   720
         TabIndex        =   2
         ToolTipText     =   "Localizar"
         Top             =   5000
         Width           =   3345
         _Version        =   65536
         _ExtentX        =   5909
         _ExtentY        =   1693
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmLivCiapIcms.frx":0624
      End
      Begin Threed.SSCommand CmdRel 
         Height          =   960
         Left            =   4020
         TabIndex        =   5
         ToolTipText     =   "Localizar"
         Top             =   5000
         Width           =   3345
         _Version        =   65536
         _ExtentX        =   5909
         _ExtentY        =   1693
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "frmLivCiapIcms.frx":093E
      End
      Begin VB.Label LblNavegacao 
         BackColor       =   &H8000000D&
         Caption         =   "EMPRESA                               BASECALCULO       FATOR       VALOR ICMS"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   225
         Left            =   690
         TabIndex        =   4
         Top             =   300
         Width           =   9900
      End
   End
End
Attribute VB_Name = "FrmLivCiapIcms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
End Sub
Private Sub CmdOk_Click()
    Screen.MousePointer = vbHourglass
    '-----------------------------------------------------------------------------
    Lista.Clear
    '-----------------------------------------------------------------------------
    'LblTotalCredito = MFormat(MVal(TxtValorCredito) + MVal(TxtValorCreditoST) + MVal(TxtValorCreditoCT) + MVal(TxtValorCreditoDA) + MVal(TxtValorIcmsDifal), "999999999999#,##")
    '-----------------------------------------------------------------------------
    SQL = " SELECT" + Chr(13)
    SQL = SQL + " M.Empresa," + Chr(13)
    SQL = SQL + " E.Nome," + Chr(13)
     
   
    SQL = SQL + " SUM(M.Debito) AS BaseCalculo," + Chr(13)
    SQL = SQL + " F.Fator AS Fator," + Chr(13)
    SQL = SQL + " ROUND (SUM(M.Debito) * F.Fator,2) AS ValorIcms" + Chr(13)
    SQL = SQL + " FROM LivCiapMov M, LivCiapFatorItem F,CadEmpresa E" + Chr(13)
    SQL = SQL + " WHERE TO_CHAR (M.Data, 'Mmrr') = F.MesAno" + Chr(13)
    SQL = SQL + "       AND M.Empresa = F.Empresa" + Chr(13)
    SQL = SQL + "       AND M.Empresa = E.Codigo" + Chr(13)
    SQL = SQL + "       AND M.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "       AND M.Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "       AND F.Codigo = '48'" + Chr(13)
    SQL = SQL + " GROUP BY M.Empresa," + Chr(13)
    SQL = SQL + "          E.Nome," + Chr(13)
    SQL = SQL + "          F.Fator" + Chr(13)
    SQL = SQL + " ORDER BY M.Empresa" + Chr(13)
    
    '-----------------------------------------------------------------------------
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TotalBase = 0
    TotalValor = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Empresa") + "-" + MLeftSt(TblCons("Nome"), 30) + "  "
            Ms = Ms + PFormat(TblCons("BaseCalculo"), "999.999.99#,##") + " "
            Ms = Ms + PFormat(TblCons("Fator"), "9999#,#######") + " "
            Ms = Ms + PFormat(TblCons("ValorIcms"), "999.999.99#,##")
            TotalBase = TotalBase + TblCons("BaseCalculo")
            TotalValor = TotalValor + TblCons("ValorIcms")
            Lista.AddItem (Ms)
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    Set TblCons = Nothing
    Lista.AddItem ("")
    '-----------------------------------------------------------------------------
    Ms = "   " + MRightSt("TOTAL :", 30) + "  "
    Ms = Ms + PFormat(TotalBase, "999.999.99#,##") + " "
    Ms = Ms + "             " + " "
    Ms = Ms + PFormat(TotalValor, "999.999.99#,##")
    Lista.AddItem (Ms)
    '-----------------------------------------------------------------------------
    Screen.MousePointer = 0
End Sub
Private Sub CmdRel_Click()
    If Lista.ListCount = 0 Then Exit Sub
    Open "C:\Linner\Video.Txt" For Output As #1
    Print #1, String(80, "#")
    Print #1, MCenterSt(UCase(Me.Caption) + "    DATA : " + MDataUlt(TblWorkEmp("Data")), 80)
    Print #1, String(80, "#")
    Print #1,
    Print #1, LblNavegacao.Caption
    Print #1, String(80, "-")
    For A = 0 To Lista.ListCount - 1
        Print #1, Lista.List(A)
    Next A
    Print #1, String(80, "#")
    Close
    RetVal = Shell("Notepad.Exe C:\Linner\Video.Txt", vbMaximizedFocus)
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub


