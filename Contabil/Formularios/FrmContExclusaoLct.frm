VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmContExclusaoLct 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Exclusão de Lançamentos por Registros"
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
   Icon            =   "FrmContExclusaoLct.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraPrincipal 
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
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir"
         Enabled         =   0   'False
         Height          =   900
         Left            =   720
         Picture         =   "FrmContExclusaoLct.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   5190
         Width           =   4000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Sair"
         Height          =   900
         Left            =   6700
         Picture         =   "FrmContExclusaoLct.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   5200
         Width           =   4000
      End
      Begin VB.Frame Frame1 
         ForeColor       =   &H000000C0&
         Height          =   705
         Left            =   700
         TabIndex        =   13
         Top             =   4440
         Width           =   10000
         Begin VB.TextBox TxtRegistroMax 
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
            Left            =   8040
            MaxLength       =   10
            TabIndex        =   21
            Top             =   210
            Width           =   1710
         End
         Begin VB.TextBox TxtRegistroMin 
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
            Left            =   5940
            MaxLength       =   10
            TabIndex        =   19
            Top             =   210
            Width           =   1710
         End
         Begin VB.TextBox TxtDataIni 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1350
            MaxLength       =   10
            TabIndex        =   15
            Top             =   210
            Width           =   1150
         End
         Begin VB.TextBox TxtDataFin 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2730
            MaxLength       =   10
            TabIndex        =   17
            Top             =   210
            Width           =   1150
         End
         Begin VB.Label Label1 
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
            Left            =   7800
            TabIndex        =   20
            Top             =   270
            Width           =   90
         End
         Begin VB.Label LblRegistros 
            AutoSize        =   -1  'True
            Caption         =   "&Registros :"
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
            Left            =   4860
            TabIndex        =   18
            Top             =   270
            Width           =   900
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
            Height          =   210
            Left            =   850
            TabIndex        =   14
            Top             =   270
            Width           =   435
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
            Left            =   2550
            TabIndex        =   16
            Top             =   270
            Width           =   90
         End
      End
      Begin Threed.SSFrame FraCod 
         Height          =   3705
         Left            =   120
         TabIndex        =   1
         Top             =   270
         Width           =   11205
         _Version        =   65536
         _ExtentX        =   19764
         _ExtentY        =   6535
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
         Begin VB.Frame FraLista 
            Height          =   3465
            Left            =   9600
            TabIndex        =   26
            Top             =   -570
            Visible         =   0   'False
            Width           =   10965
            Begin VB.CheckBox ChkTodos 
               Height          =   210
               Left            =   120
               TabIndex        =   28
               ToolTipText     =   "Marcar e Desmarcar Todos"
               Top             =   0
               Width           =   160
            End
            Begin VB.ListBox Lista 
               Height          =   2940
               Left            =   60
               Style           =   1  'Checkbox
               TabIndex        =   27
               Top             =   270
               Width           =   10815
            End
            Begin VB.Label LblTit 
               BackColor       =   &H8000000D&
               Caption         =   "   Registro   Data   Lote  Debite     Credite          Valor Histórico"
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   195
               Left            =   60
               TabIndex        =   29
               Top             =   0
               Width           =   10785
            End
         End
         Begin VB.CommandButton CmdOk 
            Caption         =   "&Selecionar"
            Enabled         =   0   'False
            Height          =   1440
            Left            =   8400
            Picture         =   "FrmContExclusaoLct.frx":149E
            Style           =   1  'Graphical
            TabIndex        =   22
            ToolTipText     =   "Selecionar Registros"
            Top             =   1110
            Width           =   1755
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   3
            Left            =   200
            TabIndex        =   5
            Top             =   900
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "03 - Folha de Pagamento"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   2
            Left            =   200
            TabIndex        =   4
            Top             =   600
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "02 - Financeiro "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   6
            Left            =   200
            TabIndex        =   8
            Top             =   1800
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "06 - Vendas e Faturamento   (PEDIDOS)     "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   1
            Left            =   200
            TabIndex        =   3
            Top             =   300
            Width           =   3405
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "01 - Compras e Entradas Diversas  (GEMS)"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   5
            Left            =   200
            TabIndex        =   7
            Top             =   1500
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "05 - Ativo Fixo e Patrimônio "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   4
            Left            =   200
            TabIndex        =   6
            Top             =   1200
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "04 - Movimentação de Almoxarifado"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   9
            Left            =   200
            TabIndex        =   11
            Top             =   2850
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "99 - Apuração de Resultado"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   0
            Left            =   195
            TabIndex        =   12
            Top             =   3240
            Width           =   1845
            _Version        =   65536
            _ExtentX        =   3254
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "00 - Demais Lotes"
            ForeColor       =   192
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   7
            Left            =   200
            TabIndex        =   9
            Top             =   2130
            Width           =   3400
            _Version        =   65536
            _ExtentX        =   5997
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "07 - Vendas e Faturamento   (ECFs)     "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   195
            Index           =   8
            Left            =   180
            TabIndex        =   10
            Top             =   2490
            Width           =   3795
            _Version        =   65536
            _ExtentX        =   6703
            _ExtentY        =   353
            _StockProps     =   78
            Caption         =   "08 - Integração Completa Superus "
            ForeColor       =   128
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.47
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptTipo 
            Height          =   285
            Index           =   100
            Left            =   5280
            TabIndex        =   2
            Top             =   2460
            Width           =   1845
            _Version        =   65536
            _ExtentX        =   3254
            _ExtentY        =   503
            _StockProps     =   78
            Caption         =   "XX - Nenhum"
            ForeColor       =   192
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Não serão apresentados Lançamentos em Lote"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   4470
            TabIndex        =   31
            Top             =   3120
            Width           =   6555
         End
         Begin VB.Label LblEmpresa 
            AutoSize        =   -1  'True
            Caption         =   "01-MATRIZ"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   21.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   510
            Left            =   4740
            TabIndex        =   30
            Top             =   300
            Width           =   2265
         End
      End
      Begin VB.Label LblMsn 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "OS LANÇAMENTOS CONSTANTE NESTA LISTA SÃO APENAS OS NÃO BLOQUEADOS E EFETIVADOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   240
         Left            =   700
         TabIndex        =   25
         Top             =   4140
         Width           =   10000
      End
   End
End
Attribute VB_Name = "FrmContExclusaoLct"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Lote As String
Dim Dats As String
Dim TabelaDestinatario As String
Dim Ordem As Boolean
Dim vEmpCont As String
Dim vEmpVinc As String
'****************************************************************************************************************************
Dim ClickLista As Boolean
Dim ClickTodos As Boolean
'****************************************************************************************************************************
Dim Excluido As Boolean
Private Sub Form_Load()
ServerOk = "OK"
AjusteAutomatico = False
Me.Height = 6885
Me.Width = 11595
Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
'****************************************************************************************************************************
DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
For A = 1 To 31
If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
Next A
MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
'****************************************************************************************************************************
TxtDataIni = DataIni
TxtDataFin = DataFin
'****************************************************************************************************************************
LblTit = "   REGISTRO  DATA   LOTE    DEBITE     CREDITE    VALOR HISTÓRICO"
'****************************************************************************************************************************
OptTipo(100).Value = True
OptTipo(100).Top = 10000
'****************************************************************************************************************************
Me.Show: DoEvents
'****************************************************************************************************************************
FraLista.Top = 150
FraLista.Left = 150
'****************************************************************************************************************************
If TabelaExiste("VI_SL_SUPERUS") Then
'****************************************************************************************************************************
SQL = "SELECT * From ContFechaSuperus" + Chr(13)
SQL = SQL + " WHERE " + Chr(13)
SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND " + Chr(13)
SQL = SQL + " MesAno = " + MSqlStr(Format(TxtDataIni, "MMYYYY")) + Chr(13)
Set TblCons = AbreTabela.SqlSELECT(SQL)
If Not (TblCons.EOF) Then
MsgBox "Período Contábil Encerrado {Bloqueado}!!!!", vbInformation, "Mensagem..."
OptTipo(0).Enabled = False
OptTipo(1).Enabled = False
OptTipo(2).Enabled = False
OptTipo(3).Enabled = False
OptTipo(4).Enabled = False
OptTipo(5).Enabled = False
OptTipo(6).Enabled = False
OptTipo(7).Enabled = False
OptTipo(9).Enabled = False
CmdExcluir.Enabled = False
Set TblCons = Nothing
Exit Sub
End If
'****************************************************************************************************************************
End If

SQL = " UPDATE ContLancamento SET" + Chr(13)
SQL = SQL + " Vinculado = SUBSTR(LOTE,1,1)" + Chr(13)
SQL = SQL + " WHERE NVL(Vinculado,'X') <>  SUBSTR(LOTE,1,1)"
AbreTabela.SqlSELECT (SQL)

CmdExcluir.Enabled = False



TxtRegistroMin.SetFocus
End Sub
Private Sub CmdOk_Click()
Lista.Clear
FraLista.Visible = True
DoEvents
Screen.MousePointer = vbHourglass
SQL = "SELECT L.Registro,L.Data,L.Lote,D.Classificacao As Debite,C.Classificacao As Credite,L.Valor,L.Historico" + Chr(13)
SQL = SQL + " FROM ContLancamento L,ContPlano D,ContPlano C" + Chr(13)
SQL = SQL + " WHERE L.Debite = D.Redutor" + Chr(13)
SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
SQL = SQL + " AND   L.Empresa = D.Empresa" + Chr(13)
SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
SQL = SQL + " AND   L.Efetivado IS NULL " + Chr(13)
SQL = SQL + " AND   L.Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   L.Registro " + MSqlStrBt(TxtRegistroMin, TxtRegistroMax) + Chr(13)
SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   L.Debite <> '00000-0'" + Chr(13)
SQL = SQL + " AND   L.Credite <> '00000-0'" + Chr(13)
If OptTipo(0).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("000000") + " AND  " + MSqlStr("099999") + Chr(13)
If OptTipo(1).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("100000") + " AND  " + MSqlStr("199999") + Chr(13)
If OptTipo(2).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("200000") + " AND  " + MSqlStr("299999") + Chr(13)
If OptTipo(3).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("300000") + " AND  " + MSqlStr("399999") + Chr(13)
If OptTipo(4).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("400000") + " AND  " + MSqlStr("499999") + Chr(13)
If OptTipo(5).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("500000") + " AND  " + MSqlStr("599999") + Chr(13)
If OptTipo(6).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("600000") + " AND  " + MSqlStr("699999") + Chr(13)
If OptTipo(7).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("700000") + " AND  " + MSqlStr("799999") + Chr(13)
If OptTipo(8).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("800000") + " AND  " + MSqlStr("899999") + Chr(13)
If OptTipo(9).Value = True Then SQL = SQL + " AND   L.Lote BETWEEN  " + MSqlStr("900000") + " AND  " + MSqlStr("999999") + Chr(13)
SQL = SQL + " ORDER BY Registro"
'************************************************************************************************************************
Set TblCons = AbreTabela.SqlSELECT(SQL)
A = 0
If Not (TblCons.EOF) Then
TblCons.MoveFirst
While Not (TblCons.EOF)
Ms = TblCons("Registro") + " "
Ms = Ms + Format(TblCons("Data"), "DD/MM/YYYY") + " "
Ms = Ms + TblCons("Lote") + " "
Ms = Ms + TblCons("Debite") + " "
Ms = Ms + TblCons("Credite") + " "
Ms = Ms + PFormat(TblCons("Valor"), "999.999.99#,##") + " "
Ms = Ms + TblCons("Historico") + " "
Lista.AddItem (Ms)
A = A + 1
If A = 32767 Then
Me.Hide
MsgBox "Selecione uma sequência até 32767 itens ...", vbInformation, "Atenção"
Me.Show: DoEvents
GoTo 1000
End If
TblCons.MoveNext
Wend
End If
Set TblCons = Nothing
'*****************************************************************************************************'
1000
Screen.MousePointer = 0
End Sub
Private Sub TxtData_DblClick()
If Trim(TxtData) = "" Then TxtData = "X": LblData.Caption = CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY")): Exit Sub
If Trim(TxtData) = "X" Then TxtData = "": LblData.Caption = "DO MOVIMENTO": Exit Sub
End Sub
Private Sub TxtData_GotFocus()
TxtData.SelStart = 0
TxtData.SelLength = Len(TxtData)
TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase$(Chr(KeyAscii)))
If KeyAscii = 8 Then Exit Sub
If KeyAscii = 13 Then KeyAscii = 0:  Exit Sub
If KeyAscii <> Asc("0") Then TxtData_DblClick: KeyAscii = 0: Exit Sub
If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
TxtData.BackColor = &H80000005
End Sub
Private Sub OptTipo_Click(Index As Integer, Value As Integer)
If Index = 100 Then Exit Sub
CarregaRegistros
End Sub
Private Sub CarregaRegistros()
'************************************************************************************************************************
Screen.MousePointer = vbHourglass
'************************************************************************************************************************
SQL = "SELECT MIN(REGISTRO) AS MIN,MAX(REGISTRO) AS MAX FROM ContLancamento" + Chr(13)
SQL = SQL + " WHERE Efetivado IS NULL " + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Debite <> '00000-0'" + Chr(13)
SQL = SQL + " AND   Credite <> '00000-0'" + Chr(13)
If OptTipo(0).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("000000") + " AND  " + MSqlStr("099999") + Chr(13)
If OptTipo(1).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("100000") + " AND  " + MSqlStr("199999") + Chr(13)
If OptTipo(2).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("200000") + " AND  " + MSqlStr("299999") + Chr(13)
If OptTipo(3).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("300000") + " AND  " + MSqlStr("399999") + Chr(13)
If OptTipo(4).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("400000") + " AND  " + MSqlStr("499999") + Chr(13)
If OptTipo(5).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("500000") + " AND  " + MSqlStr("599999") + Chr(13)
If OptTipo(6).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("600000") + " AND  " + MSqlStr("699999") + Chr(13)
If OptTipo(7).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("700000") + " AND  " + MSqlStr("799999") + Chr(13)
If OptTipo(8).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("800000") + " AND  " + MSqlStr("899999") + Chr(13)
If OptTipo(9).Value = True Then SQL = SQL + " AND   Lote BETWEEN  " + MSqlStr("900000") + " AND  " + MSqlStr("999999") + Chr(13)
'************************************************************************************************************************
Set TblCons = AbreTabela.SqlSELECT(SQL)
'************************************************************************************************************************
TxtRegistroMin = MNull(TblCons("Min"))
TxtRegistroMax = MNull(TblCons("Max"))
Set TblCons = Nothing
'************************************************************************************************************************
On Error Resume Next
If Len(TxtRegistroMin) = 10 And Len(TxtRegistroMax) = 10 Then
CmdOK.Enabled = True
FraPrincipal.Enabled = True
CmdOK.SetFocus
Else
CmdOK.Enabled = False
End If
'************************************************************************************************************************
Screen.MousePointer = 0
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
KeyAscii = Asc(UCase$(Chr(KeyAscii)))
If KeyAscii = 8 Then Exit Sub
If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataIni_LostFocus()
If TxtDataIni <> "" Then
MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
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
KeyAscii = Asc(UCase$(Chr(KeyAscii)))
If KeyAscii = 8 Then Exit Sub
If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataFin_LostFocus()
If TxtDataFin <> "" Then
MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
If Right(TxtDataIni, 7) <> Right(TxtDataFin, 7) Then
TxtDataIni.SetFocus
End If
End If
End Sub
Private Sub TxtRegistroMin_GotFocus()
TxtRegistroMin.SelStart = 0
TxtRegistroMin.SelLength = Len(TxtRegistroMin)
TxtRegistroMin.BackColor = &H80000016
End Sub
Private Sub TxtRegistroMin_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistroMin_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase$(Chr(KeyAscii)))
If KeyAscii = 8 Then Exit Sub
If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistroMin_LostFocus()
TxtRegistroMin.BackColor = &H80000005
If Len(TxtRegistroMin) <> 0 Then
MascTip = "##########": MascCpo = TxtRegistroMin: Mascara: TxtRegistroMin = TblWorkEmp("Empresa") + Mid(MascRet, 3)
End If
End Sub
Private Sub TxtRegistroMax_GotFocus()
TxtRegistroMax.SelStart = 0
TxtRegistroMax.SelLength = Len(TxtRegistroMax)
TxtRegistroMax.BackColor = &H80000016
End Sub
Private Sub TxtRegistroMax_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistroMax_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase$(Chr(KeyAscii)))
If KeyAscii = 8 Then Exit Sub
If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtRegistroMax_LostFocus()
TxtRegistroMax.BackColor = &H80000005
If Len(TxtRegistroMax) <> 0 Then
MascTip = "##########": MascCpo = TxtRegistroMax: Mascara: TxtRegistroMax = TblWorkEmp("Empresa") + Mid(MascRet, 3)
If Len(TxtRegistroMin) = 10 _
And Len(TxtRegistroMax) = 10 _
And (OptTipo(0).Value = True Or _
OptTipo(1).Value = True Or _
OptTipo(2).Value = True Or _
OptTipo(3).Value = True Or _
OptTipo(4).Value = True Or _
OptTipo(5).Value = True Or _
OptTipo(6).Value = True Or _
OptTipo(7).Value = True Or _
OptTipo(8).Value = True Or _
OptTipo(9).Value = True _
) Then
CmdOK.Enabled = True
CmdOK.SetFocus
Else
CmdOK.Enabled = False
End If
End If
End Sub
Private Sub ChkTodos_Click()
Screen.MousePointer = vbHourglass

ClickTodos = True

ExcluidoOk = False
CmdExcluir.Enabled = False
Lista.Visible = False
If ChkTodos.Value = 0 Then
For A = 0 To Lista.ListCount - 1
Lista.Selected(A) = False
Next A
CmdExcluir.Enabled = False
Else
For A = 0 To Lista.ListCount - 1
Lista.Selected(A) = True
Next A
CmdExcluir.Enabled = True
End If
Lista.Visible = True
Lista.TopIndex = 0
Lista.ListIndex = -1

ClickTodos = False

Screen.MousePointer = 0
End Sub
Private Sub Lista_Click()
If ClickTodos = True Then Exit Sub
CmdExcluir.Enabled = False
For A = 0 To Lista.ListCount - 1
If Lista.Selected(A) = True Then
CmdExcluir.Enabled = True
Exit Sub
End If
Next A
End Sub
Private Sub CmdExcluir_Click()
AjusteAutomatico = True
Tit = LblMsn.Caption
If OptTipo(0) = True Then Tipo = 0
If OptTipo(1) = True Then Tipo = 1
If OptTipo(2) = True Then Tipo = 2
If OptTipo(3) = True Then Tipo = 3
If OptTipo(4) = True Then Tipo = 4
If OptTipo(5) = True Then Tipo = 5
If OptTipo(6) = True Then Tipo = 6
If OptTipo(7) = True Then Tipo = 7
If OptTipo(8) = True Then Tipo = 8
If OptTipo(9) = True Then Tipo = 9
'****************************************************************************************************************************
Vinculo_ContLancamento (TblWorkEmp("Data"))
'****************************************************************************************************************************
If OptTipo(1).Value = True Then Ms = "Compras e Entradas Diversas  (GEMS) ???"
If OptTipo(2).Value = True Then Ms = "Financeiro ???"
If OptTipo(3).Value = True Then Ms = "Folha de Pagamento ???"
If OptTipo(4).Value = True Then Ms = "Movimentação de Almoxarifado ???"
If OptTipo(5).Value = True Then Ms = "Ativo Fixo e Patrimônio ???"
If OptTipo(6).Value = True Then Ms = "Vendas e Faturamento   (PEDIDOS) ???"
If OptTipo(7).Value = True Then Ms = "Vendas e Faturamento   (ECFs) ???"
If OptTipo(8).Value = True Then Ms = "Integração Superus ???"
If OptTipo(9).Value = True Then Ms = "Apuração de Resultado ???"
Me.Hide
Msg = MsgBox(UCase("DESEJA REALMENTE" + Chr(13) + Chr(13) + "EXCLUIR E DESMARCAR" + Chr(13) + Chr(13) + "TODOS OS REGISTROS" + Chr(13) + Chr(13) + Ms), vbExclamation + vbYesNo, "Atenção!")
Me.Show: DoEvents
If Msg = vbNo Then
Exit Sub
End If
Excluido = True
FraPrincipal.Enabled = False
'************************************************************************************************************************
Screen.MousePointer = vbHourglass
'************************************************************************************************************************
If OptTipo(0).Value = True Then
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("0") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("0") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("0") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
End If
'************************************************************************************************************************
'************************************************************************************************************************
If OptTipo(1).Value = True Then
LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DA GEMS...": DoEvents
SQL = "UPDATE EstGems SET" + Chr(13)
SQL = SQL + " RegContabil = NULL" + Chr(13)
SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + " AND   TipoGems IN ('1','2')" + Chr(13)
SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "RegContabil") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("1") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("1") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("1") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
End If
'************************************************************************************************************************
If OptTipo(2).Value = True Then
LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DO FINANCEIRO...": DoEvents
SQL = "UPDATE FinMovimento SET" + Chr(13)
SQL = SQL + " RegContabil = NULL" + Chr(13)
SQL = SQL + " WHERE (" + Chr(13)
SQL = SQL + "        Conciliado IS NULL AND Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + "        OR" + Chr(13)
SQL = SQL + "        Conciliado BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + "       )" + Chr(13)
SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "RegContabil") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO FINANCEIRO NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("2") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO FINANCEIRO NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("2") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO FINANCEIRO NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("2") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
If TabelaExiste("CONTCONTABILIZACAO") Then
LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO FINANCEIRO ...": DoEvents
SQL = " DELETE ContContabilizacao" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Origem = " + MSqlStr("02") + Chr(13)
AbreTabela.SqlSELECT (SQL)
End If
End If
'********************************************************************************************************************************
If OptTipo(3).Value = True Then
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("3") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("3") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA FOLHA NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("3") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO FOLHA ...": DoEvents
SQL = " DELETE ContContabilizacao" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Origem = " + MSqlStr("03") + Chr(13)
AbreTabela.SqlSELECT (SQL)
End If
'********************************************************************************************************************************

If OptTipo(4).Value = True Then
LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DA GEMS...": DoEvents
SQL = "UPDATE EstGems SET" + Chr(13)
SQL = SQL + " RegContabil = NULL" + Chr(13)
SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + " AND   TipoGems IN ('3','4')" + Chr(13)
SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "RegContabil") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("4") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("4") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA GEMS NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("4") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
If TabelaExiste("CONTCONTABILIZACAO") Then
LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO ESTOQUE ...": DoEvents
SQL = " DELETE ContContabilizacao" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Origem = " + MSqlStr("04") + Chr(13)
AbreTabela.SqlSELECT (SQL)
End If
End If
'************************************************************************************************************************
If OptTipo(5).Value = True Then
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO PATRIMÔNIO NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("5") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO PATRIMÔNIO NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("5") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO PATRIMÔNIO NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("5") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
End If
'************************************************************************************************************************
If OptTipo(6).Value = True Then
LblMsn.Caption = "DESMARCANDO REGISTROS CONTÁBEIS DO VENDAPEDIDO...": DoEvents
SQL = "UPDATE VendaPedido SET" + Chr(13)
SQL = SQL + " RegContabil = NULL" + Chr(13)
SQL = SQL + " WHERE DataPedido BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "RegContabil") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAPEDIDO NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("6") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAPEDIDO NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("6") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAPEDIDO NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("6") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
If TabelaExiste("CONTCONTABILIZACAO") Then
LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO VENDAPEDIDO ...": DoEvents
SQL = " DELETE ContContabilizacao" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Origem = " + MSqlStr("06") + Chr(13)
AbreTabela.SqlSELECT (SQL)
End If
End If
'************************************************************************************************************************
If OptTipo(7).Value = True Then
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = "UPDATE VendaEcf SET" + Chr(13)
SQL = SQL + " RegContabil = NULL" + Chr(13)
SQL = SQL + " WHERE Data BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "RegContabil") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("7") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("7") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO VENDAEFC NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("7") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
If TabelaExiste("CONTCONTABILIZACAO") Then
LblMsn.Caption = "EXCLUINDO REGISTROS DE CONTABILIZACAO VENDAECF ...": DoEvents
SQL = " DELETE ContContabilizacao" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Origem = " + MSqlStr("07") + Chr(13)
AbreTabela.SqlSELECT (SQL)
End If
End If
If OptTipo(8).Value = True Then
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DA LIVCTE ...": DoEvents
SQL = "UPDATE LivCte SET " + Chr(13)
SQL = SQL + " RegContabil = NULL" + Chr(13)
SQL = SQL + " WHERE Emissao BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + " AND    RegContabil       IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = "UPDATE " + CaminhoSistemaTerceiros + ".TB_SL_LANCCONT_CAPA SET " + Chr(13)
SQL = SQL + " Efetivado = NULL" + Chr(13)
SQL = SQL + " WHERE DataLancamento BETWEEN " + MSqlDat(TxtDataIni) + " AND " + MSqlDat(TxtDataFin) + Chr(13)
SQL = SQL + " AND   (Efetivado)        IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOCCUSTO ...": DoEvents
SQL = " DELETE ContLancamentoCCusto" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'****************************************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTOVINCULO ...": DoEvents
SQL = " DELETE ContLancamentovinculo" + Chr(13)
SQL = SQL + " WHERE (Registro,Empresa) IN(" + Chr(13)
SQL = SQL + "                             SELECT Registro,Empresa FROM ContLancamento" + Chr(13)
SQL = SQL + "                             WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + "                             AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + "                             AND   Vinculado = " + MSqlStr("8") + Chr(13)
SQL = SQL + "                            " + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
SQL = SQL + "                            )" + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
LblMsn.Caption = "EXCLUINDO REGISTROS CONTÁBEIS DO TB_SL_LANCCONT_CAPA NA CONTLANCAMENTO ...": DoEvents
SQL = " DELETE ContLancamento" + Chr(13)
SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
SQL = SQL + " AND   Data " + MSqlDatBt(TxtDataIni, TxtDataFin) + Chr(13)
SQL = SQL + " AND   Vinculado = " + MSqlStr("8") + Chr(13)
SQL = SQL + PLstSel("A", Lista, 10, "L", True, "Registro") + Chr(13)
AbreTabela.SqlSELECT (SQL)
'*****************************************************************************************************
End If
'*********************************************************************************************************
Screen.MousePointer = 0
'*********************************************************************************************************
Me.Hide
'*********************************************************************************************************
MsgBox "Excluido com Sucesso ...", vbInformation, "Atenção"
'*********************************************************************************************************
Me.Show: DoEvents
'*********************************************************************************************************
Lista.Clear
FraLista.Visible = False
DoEvents
FraPrincipal.Enabled = True
'*********************************************************************************************************
CmdExcluir.Enabled = False
'*********************************************************************************************************
DoEvents
CarregaRegistros
'*********************************************************************************************************
End Sub

Private Sub CmdCancel_Click()
Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)

ServerOk = ""

If Excluido = True Then
FrmContAjuste.Show
End If

End Sub


