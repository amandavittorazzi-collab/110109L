VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivSpedPisCofinsApurCofins 
   Caption         =   "Apuração do Cofins"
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
   Icon            =   "FrmLivSpedPisCofinsApurCofins.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   6195
         Left            =   30
         TabIndex        =   1
         Top             =   105
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   10927
         _Version        =   393216
         Tabs            =   2
         Tab             =   1
         TabsPerRow      =   2
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "CRÉDITOS"
         TabPicture(0)   =   "FrmLivSpedPisCofinsApurCofins.frx":030A
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame2"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "DÉBITOS"
         TabPicture(1)   =   "FrmLivSpedPisCofinsApurCofins.frx":0326
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "Frame3"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame Frame3 
            Height          =   5715
            Left            =   120
            TabIndex        =   15
            Top             =   330
            Width           =   11025
            Begin VB.ListBox ListaM600 
               BackColor       =   &H00E0E0E0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   30
               TabIndex        =   17
               Top             =   420
               Width           =   10905
            End
            Begin VB.ListBox ListaM610 
               BackColor       =   &H00FFC0C0&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   30
               TabIndex        =   19
               Top             =   2070
               Width           =   10905
            End
            Begin VB.ListBox ListaM620 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   60
               Sorted          =   -1  'True
               TabIndex        =   21
               ToolTipText     =   "Duplo Click para Excluir"
               Top             =   3750
               Width           =   10905
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   3
               Left            =   2430
               MaxLength       =   6
               TabIndex        =   25
               Top             =   5190
               Width           =   1095
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   0
               Left            =   90
               MaxLength       =   1
               TabIndex        =   22
               Top             =   5190
               Width           =   525
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   2
               Left            =   1950
               MaxLength       =   2
               TabIndex        =   24
               Top             =   5190
               Width           =   435
            End
            Begin VB.TextBox TxtM620 
               Height          =   345
               Index           =   4
               Left            =   3510
               TabIndex        =   26
               Top             =   5190
               Width           =   6675
            End
            Begin VB.CommandButton Cmd220Gravar 
               Height          =   465
               Left            =   10320
               Picture         =   "FrmLivSpedPisCofinsApurCofins.frx":0342
               Style           =   1  'Graphical
               TabIndex        =   27
               ToolTipText     =   "Gravar e Recalcular"
               Top             =   5130
               Width           =   555
            End
            Begin VB.TextBox TxtM620 
               Alignment       =   1  'Right Justify
               Height          =   345
               Index           =   1
               Left            =   630
               MaxLength       =   14
               TabIndex        =   23
               Top             =   5190
               Width           =   1305
            End
            Begin VB.Label LblM600 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "REGISTRO CODCRED    VR.PIS    ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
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
               Height          =   285
               Left            =   60
               TabIndex        =   16
               Top             =   210
               Width           =   10905
            End
            Begin VB.Label LblM610 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "NATBCCRED  CSTPIS        VLBCPISTOT          VLBCPISNC            VLBCPIS"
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
               Height          =   285
               Left            =   60
               TabIndex        =   18
               Top             =   1860
               Width           =   10905
            End
            Begin VB.Label LblM620 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "LblM620"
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
               Height          =   285
               Left            =   90
               TabIndex        =   20
               Top             =   3540
               Width           =   10905
            End
         End
         Begin VB.Frame Frame2 
            Height          =   5715
            Left            =   -74880
            TabIndex        =   2
            Top             =   330
            Width           =   11025
            Begin VB.TextBox TxtM510 
               Alignment       =   1  'Right Justify
               Height          =   345
               Index           =   1
               Left            =   630
               MaxLength       =   14
               TabIndex        =   10
               Top             =   5190
               Width           =   1305
            End
            Begin VB.CommandButton Cmd110Gravar 
               Height          =   465
               Left            =   10320
               Picture         =   "FrmLivSpedPisCofinsApurCofins.frx":064E
               Style           =   1  'Graphical
               TabIndex        =   14
               ToolTipText     =   "Gravar e Recalcular"
               Top             =   5130
               Width           =   555
            End
            Begin VB.TextBox TxtM510 
               Height          =   345
               Index           =   4
               Left            =   3510
               TabIndex        =   13
               Top             =   5190
               Width           =   6675
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   2
               Left            =   1950
               MaxLength       =   2
               TabIndex        =   11
               Top             =   5190
               Width           =   435
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   0
               Left            =   90
               MaxLength       =   1
               TabIndex        =   9
               Top             =   5190
               Width           =   525
            End
            Begin VB.TextBox TxtM510 
               Alignment       =   2  'Center
               Height          =   345
               Index           =   3
               Left            =   2430
               MaxLength       =   6
               TabIndex        =   12
               Top             =   5190
               Width           =   1095
            End
            Begin VB.ListBox ListaM510 
               BackColor       =   &H00C0FFFF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   60
               Sorted          =   -1  'True
               TabIndex        =   8
               ToolTipText     =   "Duplo Click para Excluir"
               Top             =   3750
               Width           =   10905
            End
            Begin VB.ListBox ListaM505 
               BackColor       =   &H00FFC0FF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   30
               TabIndex        =   6
               Top             =   2070
               Width           =   10905
            End
            Begin VB.ListBox ListaM500 
               BackColor       =   &H00C0E0FF&
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   30
               TabIndex        =   4
               Top             =   420
               Width           =   10905
            End
            Begin VB.Label LblM510 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "INDAJ       VALOR CODAJ NUMDOC DESCRIÇÃO"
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
               Height          =   285
               Left            =   90
               TabIndex        =   7
               Top             =   3540
               Width           =   10905
            End
            Begin VB.Label LblM505 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "NATBCCRED  CSTPIS        VLBCPISTOT          VLBCPISNC            VLBCPIS"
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
               Height          =   285
               Left            =   60
               TabIndex        =   5
               Top             =   1860
               Width           =   10905
            End
            Begin VB.Label LblM500 
               BackColor       =   &H8000000D&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "REGISTRO CODCRED    VR.PIS    ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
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
               Height          =   285
               Left            =   60
               TabIndex        =   3
               Top             =   210
               Width           =   10905
            End
         End
      End
   End
End
Attribute VB_Name = "FrmLivSpedPisCofinsApurCofins"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DataInicio As String
Dim DataTermino  As String
Dim Registro As Variant
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    DataInicio = MDataPri(TblWorkEmp("Data"))
    DataTermino = MDataUlt(TblWorkEmp("Data"))
    CarregaListaM500
    CarregaListaM600
    TabNavegacao.Tab = 0
End Sub
Private Sub CarregaListaM500()
    LblM500 = "REGISTRO CODCRED INDCRE V.COFINS   ALIQ     VR.CRED    VR.ACRES    VR.REDUC    VR.SALDO"
    ListaM500.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Registro,CodCred,IndCredOri,VlBcCofins,AliqCofins,VlCred,VlAjusAcres,VlAjusReduc,SldCred" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Registro") + " "
            Ms = Ms + MLeftSt(TblCons("CodCred"), 3) + "     "
            Ms = Ms + MLeftSt(TblCons("IndCredOri"), 1) + " "
            Ms = Ms + PFormat(TblCons("VlBcCofins"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("AliqCofins"), "#,####") + " "
            Ms = Ms + PFormat(TblCons("VlCred"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusAcres"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusReduc"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("SldCred"), "9999999#,##") + " "
            ListaM500.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM500.ListIndex = 0
    ListaM500.TopIndex = 0
End Sub
Private Sub ListaM500_Click()
    CarregaListaM505
    CarregaListaM510
End Sub
Private Sub CarregaListaM505()
    LblM505 = "NATBCCRED CSTCOFINS   VLBCCOFINSTOT       VLBCCOFINSNC         VLBCCOFINS"
    ListaM505.Clear
    '****************************************************************************************************************************
    SQL = " SELECT NatBcCred,CstCofins,VlBcCofinsTot,VlBcCofinsNc,VlBcCofins" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM505" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    SQL = SQL + " ORDER BY NatBcCred"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "    " + MLeftSt(TblCons("NatBcCred"), 2) + "        "
            Ms = Ms + MLeftSt(TblCons("CstCofins"), 2) + "        "
            Ms = Ms + PFormat(TblCons("VlBcCofinsTot"), "9999999#,##") + "        "
            Ms = Ms + PFormat(TblCons("VlBcCofinsNc"), "9999999#,##") + "        "
            Ms = Ms + PFormat(TblCons("VlBcCofins"), "9999999#,##") + "        "
            ListaM505.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM505.ListIndex = -1
    ListaM505.TopIndex = 0
End Sub
Private Sub CarregaListaM510()
    LblM510 = "INDAJ       VALOR CODAJ NUMDOC DESCRIÇÃO"
    ListaM510.Clear
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCred = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND   IndCredOri = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND   AliqCofins = " + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("IndAj"), 1) + "   "
            Ms = Ms + PFormat(TblCons("VlAj"), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TblCons("CodAj"), 2) + "   "
            Ms = Ms + MLeftSt(TblCons("NumDoc"), 6) + " "
            Ms = Ms + MLeftSt(TblCons("DescrAj"), 60)
            ListaM510.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM510.ListIndex = -1
    ListaM510.TopIndex = 0
End Sub
Private Sub ListaM510_Click()
    TxtM510(0) = Mid(ListaM510.List(ListaM510.ListIndex), 3, 1)
    TxtM510(1) = Mid(ListaM510.List(ListaM510.ListIndex), 6, 12)
    TxtM510(2) = Mid(ListaM510.List(ListaM510.ListIndex), 20, 2)
    TxtM510(3) = Mid(ListaM510.List(ListaM510.ListIndex), 25, 6)
    TxtM510(4) = Mid(ListaM510.List(ListaM510.ListIndex), 32, 60)
    TxtM510(0).SetFocus
End Sub
Private Sub ListaM510_DblClick()
    ListaM510.RemoveItem (ListaM510.ListIndex)
End Sub
Private Sub Cmd110Gravar_Click()
    '***********************************************************************************************************
    TxtM510(0) = ""
    TxtM510(1) = ""
    TxtM510(2) = ""
    TxtM510(3) = ""
    TxtM510(4) = ""
    '***********************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCred = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND   IndCredOri = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND   AliqCofins = " + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaM510.ListCount - 1
        SQL = " INSERT INTO LivSpedPisCofinsM510 (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " CodCred," + Chr(13)
        SQL = SQL + " IndCredOri," + Chr(13)
        SQL = SQL + " AliqCofins," + Chr(13)
        SQL = SQL + " IndAj," + Chr(13)
        SQL = SQL + " VlAj," + Chr(13)
        SQL = SQL + " CodAj," + Chr(13)
        SQL = SQL + " NumDoc," + Chr(13)
        SQL = SQL + " DescRaj," + Chr(13)
        SQL = SQL + " DtRef)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + "," + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + "," + Chr(13)
        SQL = SQL + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM510.List(A), 3, 1)) + "," + Chr(13)
        SQL = SQL + MSqlNum(Mid(ListaM510.List(A), 6, 12)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM510.List(A), 20, 2)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM510.List(A), 25, 6)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM510.List(A), 32, 60)) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Next A
    CalcularM510
End Sub
Private Sub CalcularM510()
    SQL = " SELECT SUM(VlAj) AS Total FROM LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCred = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND   IndCredOri = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND   AliqCofins = " + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND   IndAj = " + MSqlStr("0") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    vlAjReduc = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " SELECT SUM(VlAj) AS Total FROM LivSpedPisCofinsM510" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCred = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 12, 3)) + Chr(13)
    SQL = SQL + " AND   IndCredOri = " + MSqlStr(Mid(ListaM500.List(ListaM500.ListIndex), 20, 1)) + Chr(13)
    SQL = SQL + " AND   AliqCofins = " + MSqlNum(Mid(ListaM500.List(ListaM500.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND   IndAj = " + MSqlStr("1") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    vlAjAcres = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " VlAjusReduc = " + MSqlNum(vlAjReduc) + "," + Chr(13)
    SQL = SQL + " VlAjusAcres = " + MSqlNum(vlAjAcres) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " IndDescCred = " + MSqlStr(0) + "," + Chr(13)
    SQL = SQL + " VlCredDisp = VlCred + VlAjusAcres - VlAjusReduc - VlCredDif" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " VlCredDesc = VlCredDisp" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM500 SET " + Chr(13)
    SQL = SQL + " SldCred = VlCredDisp - VlCredDesc" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM500.List(ListaM500.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    CarregaListaM500
End Sub
Private Sub TxtM510_GotFocus(Index As Integer)
    TxtM510(Index).SelStart = 0
    TxtM510(Index).SelLength = Len(TxtM510(Index))
    TxtM510(Index).BackColor = &H80000016
End Sub
Private Sub TxtM510_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtM510_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 4 Then
            Ms = "  " + TxtM510(0) + "   "
            Ms = Ms + PFormat(TxtM510(1), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TxtM510(2), 2) + "   "
            Ms = Ms + MLeftSt(TxtM510(3), 6) + " "
            Ms = Ms + MLeftSt(TxtM510(4), 60)
            ListaM510.AddItem (Ms)
        End If
        SendKeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtM510_LostFocus(Index As Integer)
    TxtM510(Index).BackColor = &H80000005
    If Index = 0 Then TxtM510(Index) = PFormat(TxtM510(Index), "#")
    If Index = 1 Then TxtM510(Index) = PFormat(TxtM510(Index), "99999999#,##")
    If Index = 2 Then TxtM510(Index) = PFormat(TxtM510(Index), "##")
    If Index = 3 Then TxtM510(Index) = PFormat(TxtM510(Index), "######")
End Sub
Private Sub CarregaListaM600()
    LblM600 = "REGISTRO VLTOTCONTNCPER VLTOTCREDDESC VLTOTCREDDESCANT VLTOTCONTNCDEV VLTOTCONTREC"
    ListaM600.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Registro,VlTotContNcPer,VlTotCredDesc,VlTotCredDescAnt,VlTotContNcDev,VlTotContRec" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = TblCons("Registro") + "  "
            Ms = Ms + PFormat(TblCons("VlTotContNcPer"), "9999999#,##") + "   "
            Ms = Ms + PFormat(TblCons("VlTotCredDesc"), "9999999#,##") + "      "
            Ms = Ms + PFormat(TblCons("VlTotCredDescAnt"), "9999999#,##") + "    "
            Ms = Ms + PFormat(TblCons("VlTotContNcDev"), "9999999#,##") + "  "
            Ms = Ms + PFormat(TblCons("VlTotContRec"), "9999999#,##") + "   "
            ListaM600.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM600.ListIndex = 0
    ListaM600.TopIndex = 0
End Sub
Private Sub ListaM600_Click()
    CarregaListaM610
End Sub
Private Sub ListaM610_Click()
    CarregaListaM620
End Sub
Private Sub CarregaListaM610()
    LblM610 = "CODCONT   VLRECBRT    VLBCCONT ALIQTA   VLCONTAPUR VLAJUSACRES VLAJUSREDUC   VLCONTPER"
    ListaM610.Clear
    ListaM620.Clear
    '****************************************************************************************************************************
    SQL = " SELECT CodCont,VlRecBrt,VlBcCont,AliqCofins,VlContApur,VlAjusACres,VlAjusReduc,VlContPer" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM610" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    SQL = SQL + " ORDER BY CodCont"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("CodCont"), 2) + "   "
            Ms = Ms + PFormat(TblCons("VlRecBrt"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlBcCont"), "9999999#,##") + "  "
            Ms = Ms + PFormat(TblCons("AliqCofins"), "#,####") + " "
            Ms = Ms + PFormat(TblCons("VlContApur"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusACres"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlAjusReduc"), "9999999#,##") + " "
            Ms = Ms + PFormat(TblCons("VlContPer"), "9999999#,##") + " "
            ListaM610.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM610.ListIndex = -1
    ListaM610.TopIndex = 0
End Sub
Private Sub CarregaListaM620()
    LblM620 = "INDAJ       VALOR CODAJ NUMDOC DESCRIÇÃO"
    ListaM620.Clear
    '****************************************************************************************************************************
    SQL = " SELECT *" + Chr(13)
    SQL = SQL + " FROM LivSpedPisCofinsM620" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCont = " + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
    SQL = SQL + " ORDER BY Registro"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Ms = "  " + MLeftSt(TblCons("IndAj"), 1) + "   "
            Ms = Ms + PFormat(TblCons("VlAj"), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TblCons("CodAj"), 2) + "   "
            Ms = Ms + MLeftSt(TblCons("NumDoc"), 6) + " "
            Ms = Ms + MLeftSt(TblCons("DescrAj"), 60)
            ListaM620.AddItem (Ms)
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaM620.ListIndex = -1
    ListaM620.TopIndex = 0
End Sub
Private Sub ListaM620_Click()
    TxtM620(0) = Mid(ListaM620.List(ListaM620.ListIndex), 3, 1)
    TxtM620(1) = Mid(ListaM620.List(ListaM620.ListIndex), 6, 12)
    TxtM620(2) = Mid(ListaM620.List(ListaM620.ListIndex), 20, 2)
    TxtM620(3) = Mid(ListaM620.List(ListaM620.ListIndex), 25, 6)
    TxtM620(4) = Mid(ListaM620.List(ListaM620.ListIndex), 32, 60)
    TxtM620(0).SetFocus
End Sub
Private Sub ListaM620_DblClick()
    ListaM620.RemoveItem (ListaM620.ListIndex)
End Sub
Private Sub Cmd220Gravar_Click()
    '***********************************************************************************************************
    TxtM620(0) = ""
    TxtM620(1) = ""
    TxtM620(2) = ""
    TxtM620(3) = ""
    TxtM620(4) = ""
    '***********************************************************************************************************
    SQL = " DELETE LivSpedPisCofinsM620" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCont = " + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    For A = 0 To ListaM620.ListCount - 1
        SQL = " INSERT INTO LivSpedPisCofinsM620 (" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Empresa," + Chr(13)
        SQL = SQL + " Data," + Chr(13)
        SQL = SQL + " CodCont," + Chr(13)
        SQL = SQL + " AliqCofins," + Chr(13)
        SQL = SQL + " IndAj," + Chr(13)
        SQL = SQL + " VlAj," + Chr(13)
        SQL = SQL + " CodAj," + Chr(13)
        SQL = SQL + " NumDoc," + Chr(13)
        SQL = SQL + " DescRaj," + Chr(13)
        SQL = SQL + " DtRef)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + "," + Chr(13)
        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM610.List(ListaM610.ListIndex), 3, 2)) + "," + Chr(13)
        SQL = SQL + MSqlNum(Mid(ListaM600.List(ListaM600.ListIndex), 34, 6)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM620.List(A), 3, 1)) + "," + Chr(13)
        SQL = SQL + MSqlNum(Mid(ListaM620.List(A), 6, 12)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM620.List(A), 20, 2)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM620.List(A), 25, 6)) + "," + Chr(13)
        SQL = SQL + MSqlStr(Mid(ListaM620.List(A), 32, 60)) + "," + Chr(13)
        SQL = SQL + MSqlDat(DataTermino) + ")" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    Next A
    CalcularM610
End Sub
Private Sub CalcularM610()
    SQL = " SELECT SUM(VlAj) AS Total FROM LivSpedPisCofinsM620" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCont = " + MSqlStr(Mid(ListaM610.List(ListaM600.ListIndex), 3, 2)) + Chr(13)
    SQL = SQL + " AND   AliqCofins = " + MSqlNum(Mid(ListaM600.List(ListaM600.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND   IndAj = " + MSqlStr("0") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    vlAjReduc = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " SELECT SUM(VlAj) AS Total FROM LivSpedPisCofinsM620" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   CodCont = " + MSqlStr(Mid(ListaM610.List(ListaM600.ListIndex), 3, 2)) + Chr(13)
    SQL = SQL + " AND   AliqCofins = " + MSqlNum(Mid(ListaM600.List(ListaM600.ListIndex), 34, 6)) + Chr(13)
    SQL = SQL + " AND   IndAj = " + MSqlStr("1") + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    vlAjAcres = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
    SQL = SQL + " VlAjusReduc = " + MSqlNum(vlAjReduc) + "," + Chr(13)
    SQL = SQL + " VlAjusAcres = " + MSqlNum(vlAjAcres) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " SELECT SUM(Total) AS Total FROM LivSpedPisCofinsApur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino)
    SQL = SQL + " AND   CodCont = " + MSqlStr(Mid(ListaM610.List(ListaM600.ListIndex), 3, 2)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlRecBrt = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
    SQL = SQL + " VlRecBrt = " + MSqlNum(VlRecBrt) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " SELECT SUM(BaseCofins) AS Total FROM LivSpedPisCofinsApur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino)
    SQL = SQL + " AND   CodCont = " + MSqlStr(Mid(ListaM610.List(ListaM600.ListIndex), 3, 2)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlBcCont = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
    SQL = SQL + " VlBcCont = " + MSqlNum(VlBcCont) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " SELECT SUM(Cofins) AS Total FROM LivSpedPisCofinsApur" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino)
    SQL = SQL + " AND   CodCont = " + MSqlStr(Mid(ListaM610.List(ListaM600.ListIndex), 3, 2)) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlContApur = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
    SQL = SQL + " VlContApur = " + MSqlNum(VlContApur) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM610 SET " + Chr(13)
    SQL = SQL + " VlContPer = VlContApur + VlAjusAcres - VlAjusReduc - VlContDifer + VlContDiferAnt" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    '********************************************************************************************************
    '********************************************************************************************************
    SQL = " SELECT SUM(VlCredDesc) AS Total FROM LivSpedPisCofinsM500" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlTotCredDesc = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotCredDesc = " + MSqlNum(VlTotCredDesc) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    DataInicioAnterior = MDataPri(MDataAnt(DataInicio))
    DataTerminoAnterior = MDataUlt(MDataAnt(DataInicio))
    SQL = " SELECT SUM(VlCredDescEfd) AS Total FROM LivSpedPisCofins1100" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicioAnterior) + " AND " + MSqlDat(DataTerminoAnterior)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlTotCredDescAnt = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotCredDescAnt = " + MSqlNum(VlTotCredDescAnt) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotContNcDev = VlTotContNcPer - VlTotCredDesc - VlTotCredDescAnt" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlRetNc = " + MSqlNum(0) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " SELECT SUM(VlrDedCofins) AS Total FROM LivSpedPisCofinsF700" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   IndNatDed = '0'"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VlOutDedNc = TblCons("Total")
    Set TblCons = Nothing
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlOutDedNc = " + MSqlNum(VlOutDedNc) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlContNcRec = VlTotContNcDev - VlRetNc - VlOutDedNc" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotContCumPer = " + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + " VlRetCum = VlTotContCumPer - VlRetCum - VlOutDedCum" + "," + Chr(13)
    SQL = SQL + " VlOutDedCum = " + MSqlNum(0) + "," + Chr(13)
    SQL = SQL + " VlContCumRec = " + MSqlNum(0) + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    SQL = " UPDATE LivSpedPisCofinsM600 SET " + Chr(13)
    SQL = SQL + " VlTotContRec = VlContNcRec + VlContCumRec" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataInicio) + " AND " + MSqlDat(DataTermino) + Chr(13)
    SQL = SQL + " AND   Registro = " + MSqlStr(Left(ListaM600.List(ListaM600.ListIndex), 10)) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************
    CarregaListaM600
End Sub
Private Sub TxtM620_GotFocus(Index As Integer)
    TxtM620(Index).SelStart = 0
    TxtM620(Index).SelLength = Len(TxtM620(Index))
    TxtM620(Index).BackColor = &H80000016
End Sub
Private Sub TxtM620_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtM620_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 4 Then
            Ms = "  " + TxtM620(0) + "   "
            Ms = Ms + PFormat(TxtM620(1), "9999999#,##") + "  "
            Ms = Ms + MLeftSt(TxtM620(2), 2) + "   "
            Ms = Ms + MLeftSt(TxtM620(3), 6) + " "
            Ms = Ms + MLeftSt(TxtM620(4), 60)
            ListaM620.AddItem (Ms)
        End If
        SendKeys "{TAB}"
        Exit Sub
    End If
End Sub
Private Sub TxtM620_LostFocus(Index As Integer)
    TxtM620(Index).BackColor = &H80000005
    If Index = 0 Then TxtM620(Index) = PFormat(TxtM620(Index), "#")
    If Index = 1 Then TxtM620(Index) = PFormat(TxtM620(Index), "99999999#,##")
    If Index = 2 Then TxtM620(Index) = PFormat(TxtM620(Index), "##")
    If Index = 3 Then TxtM620(Index) = PFormat(TxtM620(Index), "######")
End Sub


