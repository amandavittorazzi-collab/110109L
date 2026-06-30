VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmCadProdutoCOperacional 
   Caption         =   "Cadastro de Empresas - Custo Operacional"
   ClientHeight    =   6375
   ClientLeft      =   1965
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
   Icon            =   "FrmCadProdutoCOperacional.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6285
      Left            =   30
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      Begin VB.Frame FraCustoPrincipal 
         Caption         =   "FraCustoPrincipal"
         Height          =   3105
         Left            =   420
         TabIndex        =   1
         Top             =   2460
         Width           =   10500
         Begin VB.Frame FraCusto 
            Caption         =   "FraCusto"
            Height          =   2800
            Left            =   120
            TabIndex        =   2
            Top             =   210
            Width           =   10300
            Begin VB.HScrollBar ScrollCusto 
               Height          =   255
               LargeChange     =   1100
               Left            =   2700
               Max             =   6010
               SmallChange     =   600
               TabIndex        =   7
               Top             =   2340
               Width           =   7400
            End
            Begin VB.Frame FraCustoBotao 
               Height          =   400
               Left            =   1000
               TabIndex        =   3
               Top             =   2300
               Width           =   1300
               Begin Threed.SSCommand CmdCusto 
                  Height          =   300
                  Index           =   0
                  Left            =   0
                  TabIndex        =   4
                  ToolTipText     =   "Incluir/Alterar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoCOperacional.frx":030A
               End
               Begin Threed.SSCommand CmdCusto 
                  Height          =   300
                  Index           =   1
                  Left            =   300
                  TabIndex        =   5
                  ToolTipText     =   "Excluir"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoCOperacional.frx":0624
               End
               Begin Threed.SSCommand CmdCusto 
                  Height          =   300
                  Index           =   2
                  Left            =   600
                  TabIndex        =   6
                  ToolTipText     =   "Classificar"
                  Top             =   0
                  Width           =   300
                  _Version        =   65536
                  _ExtentX        =   529
                  _ExtentY        =   529
                  _StockProps     =   78
                  BevelWidth      =   0
                  Picture         =   "FrmCadProdutoCOperacional.frx":077E
               End
            End
            Begin VB.Frame FraCustoBase 
               Caption         =   "FraCustoBase"
               Height          =   2100
               Left            =   680
               TabIndex        =   8
               Top             =   60
               Width           =   9500
               Begin VB.Frame FraCustoNavega 
                  Caption         =   "FraCustoNavega"
                  Height          =   1250
                  Left            =   150
                  TabIndex        =   9
                  Top             =   150
                  Width           =   13300
                  Begin MSDataGridLib.DataGrid DBGridCusto 
                     Bindings        =   "FrmCadProdutoCOperacional.frx":0D18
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
                        DataField       =   "Empresa"
                        Caption         =   "Emp"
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
                        DataField       =   "Fantasia"
                        Caption         =   "Fantasia"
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
                        DataField       =   "Percentual"
                        Caption         =   "Percentual"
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
                           ColumnWidth     =   404,787
                        EndProperty
                        BeginProperty Column01 
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   3000,189
                        EndProperty
                        BeginProperty Column02 
                           Alignment       =   1
                           ColumnAllowSizing=   0   'False
                           ColumnWidth     =   1200,189
                        EndProperty
                     EndProperty
                  End
               End
               Begin VB.Frame FraCustoDados 
                  Caption         =   "                                                                                           FraCustoDados"
                  Height          =   500
                  Left            =   200
                  TabIndex        =   11
                  Top             =   1500
                  Width           =   13300
                  Begin VB.TextBox TxtGridCusto 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   2
                     Left            =   930
                     TabIndex        =   14
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridCusto 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   1
                     Left            =   645
                     TabIndex        =   13
                     Top             =   0
                     Width           =   280
                  End
                  Begin VB.TextBox TxtGridCusto 
                     BackColor       =   &H80000018&
                     Height          =   285
                     Index           =   0
                     Left            =   360
                     TabIndex        =   12
                     Top             =   0
                     Width           =   280
                  End
               End
            End
            Begin VB.CommandButton CmdCustoFirst 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoCOperacional.frx":0D30
               Style           =   1  'Graphical
               TabIndex        =   15
               Top             =   500
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdCustoPrevious 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoCOperacional.frx":15FA
               Style           =   1  'Graphical
               TabIndex        =   16
               Top             =   800
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdCustoNext 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoCOperacional.frx":1EC4
               Style           =   1  'Graphical
               TabIndex        =   17
               Top             =   1100
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin VB.CommandButton CmdCustoLast 
               Height          =   300
               Left            =   100
               Picture         =   "FrmCadProdutoCOperacional.frx":278E
               Style           =   1  'Graphical
               TabIndex        =   18
               Top             =   1400
               UseMaskColor    =   -1  'True
               Width           =   300
            End
            Begin MSComctlLib.Slider CmdCustoScroll 
               Height          =   1335
               Left            =   450
               TabIndex        =   19
               Top             =   420
               Width           =   285
               _ExtentX        =   503
               _ExtentY        =   2355
               _Version        =   393216
               OLEDropMode     =   1
               Orientation     =   1
               TickStyle       =   3
            End
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CUSTO OPERACIONAL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0040D5EA&
         Height          =   900
         Left            =   480
         TabIndex        =   20
         Top             =   420
         Width           =   8055
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2160
         Left            =   8880
         Picture         =   "FrmCadProdutoCOperacional.frx":3058
         Stretch         =   -1  'True
         Top             =   390
         Width           =   2010
      End
   End
End
Attribute VB_Name = "FrmCadProdutoCOperacional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'******************* Custo *********************************
Dim ColunaCustoSel As String
Dim WithEvents TblGridCadProdutoCOperacional As Recordset
Attribute TblGridCadProdutoCOperacional.VB_VarHelpID = -1
'***********************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
'******************* Custo *********************************
    Set TblGridCadProdutoCOperacional = New Recordset
'***********************************************************
    PosicionarGrid
    Ler_Tabela
    Me.Show
End Sub
Private Sub Ler_Tabela()
    DisplayCusto
End Sub
Private Sub Limpa_Campos()
'******************* Custo *********************************
    ScrollCusto = 0
    For A = 0 To 2
        TxtGridCusto(A) = ""
    Next A
'***********************************************************
    On Error Resume Next
    SQL = " DELETE CadProdutoCOperacional"
    AbreTabela.SqlSELECT (SQL)
    On Error GoTo 0
'***********************************************************
    On Error Resume Next
    TblGridCadProdutoCOperacional.Close
    On Error GoTo 0
    SQL = " SELECT 1 FROM DUAL"
    TblGridCadProdutoCOperacional.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCusto.DataSource = TblGridCadProdutoCOperacional
'***********************************************************
End Sub
Private Sub PosicionarGrid()
'******************* Custo *********************************
    PosL = 400
    ScrollCusto.Min = 0
    ScrollCusto.Value = 0
    ScrollCusto.Max = 0
    For A = 0 To 2
        TxtGridCusto(A).Alignment = DBGridCusto.Columns(A).Alignment
        TxtGridCusto(A).Top = 0
        TxtGridCusto(A).Left = PosL
        TxtGridCusto(A).Width = DBGridCusto.Columns(A).Width
        ScrollCusto.Max = ScrollCusto.Max + DBGridCusto.Columns(A).Width
        PosL = PosL + DBGridCusto.Columns(A).Width
    Next A
'***********************************************************
    FraCustoPrincipal.Caption = ""
    FraCusto.Caption = ""
    FraCustoBase.Caption = ""
    FraCustoNavega.Caption = ""
    FraCustoDados.Caption = ""
    FraCustoBase.BorderStyle = 0
    FraCustoNavega.BorderStyle = 0
    FraCustoDados.BorderStyle = 0
    FraCustoBotao.BorderStyle = 0
'***********************************************************
    DBGridCusto.Left = 100
    DBGridCusto.Top = 50
    DBGridCusto.Height = 1500
    DBGridCusto.Width = PosL
'***********************************************************
    FraCusto.Left = 100
    FraCusto.Top = 150
    FraCusto.Height = 2800
    FraCusto.Width = 10300
'***********************************************************
    FraCustoBase.Left = 700
    FraCustoBase.Top = 120
    FraCustoBase.Height = 2100
    FraCustoBase.Width = PosL + 100
'***********************************************************
    FraCustoNavega.Left = 0
    FraCustoNavega.Top = 0
    FraCustoNavega.Height = 1550
    FraCustoNavega.Width = PosL + 200
'***********************************************************
    FraCustoDados.Left = 0
    FraCustoDados.Top = 1600
    FraCustoDados.Height = 500
    FraCustoDados.Width = PosL + 200
'***********************************************************
    FraCustoBotao.Left = 1000
    FraCustoBotao.Top = 2300
    FraCustoBotao.Height = 400
    FraCustoBotao.Width = 1300
'***********************************************************
    CmdCustoFirst.Left = 100
    CmdCustoFirst.Top = 500
    CmdCustoFirst.Height = 300
    CmdCustoFirst.Width = 300
'***********************************************************
    CmdCustoPrevious.Left = 100
    CmdCustoPrevious.Top = 800
    CmdCustoPrevious.Height = 300
    CmdCustoPrevious.Width = 300
'***********************************************************
    CmdCustoNext.Left = 100
    CmdCustoNext.Top = 1100
    CmdCustoNext.Height = 300
    CmdCustoNext.Width = 300
'***********************************************************
    CmdCustoLast.Left = 100
    CmdCustoLast.Top = 1400
    CmdCustoLast.Height = 300
    CmdCustoLast.Width = 300
'***********************************************************
    CmdCustoScroll.Left = 500
'***********************************************************
End Sub
Private Sub ScrollCusto_Change()
'******************* Custo *********************************
    FraCustoNavega.Left = -ScrollCusto.Value
    FraCustoDados.Left = -ScrollCusto.Value
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 1 Then
        CmdCusto_Click (0)
    End If
End Sub
'***********************************************************
'******************* Custo *********************************
'***********************************************************
Private Sub CmdCusto_GotFocus(Index As Integer)
    ScrollCusto.Value = 0
    FraCustoNavega.Left = 0
End Sub
Private Sub CmdCusto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}": TabNavegacao.Tab = TabNavegacao.Tab - 1
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub CmdCusto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Unload Me
        Exit Sub
    End If
    If KeyAscii = 13 Then CmdCusto(Index).SetFocus
End Sub
Private Sub CmdCusto_Click(Index As Integer)
    If ColunaCustoSel = "" Then ColunaCustoSel = "Empresa"
    If Index = 2 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " CadProdutoCOperacional.Empresa AS " + DBGridCusto.Columns(0).DataField + " , " + Chr(13)
        SQL = SQL + " CadEmpresa.Fantasia AS " + DBGridCusto.Columns(1).DataField + " , " + Chr(13)
        SQL = SQL + " CadProdutoCOperacional.Percentual AS " + DBGridCusto.Columns(2).DataField + "   " + Chr(13)
        SQL = SQL + " FROM  " + Chr(13)
        SQL = SQL + " CadProdutoCOperacional" + " ," + Chr(13)
        SQL = SQL + " CadEmpresa"
        SQL = SQL + " WHERE " + Chr(13)
        SQL = SQL + " CadProdutoCOperacional.Empresa = CadEmpresa.Codigo " + Chr(13)
        SqlBusca = Replace(SQL, Chr(13), "")
        SqlBusca = Replace(SqlBusca, "  ", " ")
        If InStr(UCase(SqlBusca), UCase("AS " + ColunaCustoSel)) <> 0 Then
            ColClass = ""
            For A = InStr(UCase(SqlBusca), UCase("AS " + ColunaCustoSel)) - 1 To 1 Step -1
                If Mid(SqlBusca, A, 1) = " " And ColClass <> "" Then
                    Exit For
                End If
                ColClass = Mid(SqlBusca, A, 1) + ColClass
            Next A
            SQL = SQL + " ORDER BY " + ColClass + ",CadProdutoCOperacional.Empresa"
        Else
            SQL = SQL + " ORDER BY CadProdutoCOperacional.Empresa"
        End If
        '---------------------------------------------------------
        On Error Resume Next
        TblGridCadProdutoCOperacional.Close
        On Error GoTo 0
        TblGridCadProdutoCOperacional.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
        Set DBGridCusto.DataSource = TblGridCadProdutoCOperacional
        If Not (TblGridCadProdutoCOperacional.EOF) Then TblGridCadProdutoCOperacional.MoveFirst
        '---------------------------------------------------------
        CmdCustoDisp
        '---------------------------------------------------------
        Exit Sub
    End If
    If TxtGridCusto(0) = "" Then
        TxtGridCusto(0).SetFocus
        Exit Sub
    End If
    If TxtGridCusto(0) = "" Then TxtGridCusto(0).SetFocus: Exit Sub
    If TxtGridCusto(1) = "" Then TxtGridCusto(1).SetFocus: Exit Sub
    If TxtGridCusto(2) = "" Then TxtGridCusto(2) = "0,00"
    '---------------- GRAVAR -----------------
    SQL = " DELETE CadProdutoCOperacional " + Chr(13)
    SQL = SQL + "WHERE " + Chr(13)
    SQL = SQL + "Empresa = " + MSqlStr(TxtGridCusto(0))
    AbreTabela.SqlSELECT (SQL)
    If Index = 0 Then
        SQL = " INSERT INTO CadProdutoCOperacional (" + Chr(13)
        SQL = SQL + "Empresa" + ", " + Chr(13)
        SQL = SQL + "Percentual" + ") " + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(TxtGridCusto(0)) + ", " + Chr(13)
        SQL = SQL + MSqlNum(TxtGridCusto(2)) + ") " + Chr(13)
         AbreTabela.SqlSELECT (SQL)
    End If
    '---------------------------------------------------------
    DisplayCusto
    '---------------------------------------------------------
    For A = 0 To 2
        TxtGridCusto(A) = ""
    Next A
    TxtGridCusto(0).SetFocus
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtRegistro = "" Then Exit Sub
    For A = 0 To 2
        TxtGridCusto(A) = ""
    Next A
End Sub
Private Sub DisplayCusto()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " CadProdutoCOperacional.Empresa AS " + DBGridCusto.Columns(0).DataField + " , " + Chr(13)
    SQL = SQL + " CadEmpresa.Fantasia AS " + DBGridCusto.Columns(1).DataField + " , " + Chr(13)
    SQL = SQL + " CadProdutoCOperacional.Percentual AS " + DBGridCusto.Columns(2).DataField + "   " + Chr(13)
    SQL = SQL + " FROM  " + Chr(13)
    SQL = SQL + " CadProdutoCOperacional" + " ," + Chr(13)
    SQL = SQL + " CadEmpresa"
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " CadProdutoCOperacional.Empresa = CadEmpresa.Codigo " + Chr(13)
    SQL = SQL + " ORDER BY CadProdutoCOperacional.Empresa"
    '---------------------------------------------------------
    On Error Resume Next
    TblGridCadProdutoCOperacional.Close
    On Error GoTo 0
    TblGridCadProdutoCOperacional.Open SQL, Arquivo, adOpenStatic, adLockOptimistic
    Set DBGridCusto.DataSource = TblGridCadProdutoCOperacional
    If Not (TblGridCadProdutoCOperacional.EOF) Then TblGridCadProdutoCOperacional.MoveLast
'***********************************************************
    CmdCustoScroll.Min = 1
    If TblGridCadProdutoCOperacional.RecordCount > 2 Then
       CmdCustoScroll.Max = TblGridCadProdutoCOperacional.RecordCount
    Else
       CmdCustoScroll.Max = 2
    End If
    CmdCustoScroll.Value = CmdCustoScroll.Max
'***********************************************************
End Sub
Private Sub CmdCustoFirst_Click()
    On Error Resume Next
    If Not (TblGridCadProdutoCOperacional.EOF) Then TblGridCadProdutoCOperacional.MoveFirst
    CmdCustoFirst.SetFocus
'***********************************************************
    CmdCustoScroll.Min = 1
    CmdCustoScroll.Value = 1
    CmdCustoDisp
'***********************************************************
End Sub
Private Sub CmdCustoPrevious_Click()
    On Error Resume Next
    If Not TblGridCadProdutoCOperacional.BOF Then TblGridCadProdutoCOperacional.MovePrevious
    If DBGridCusto.Row < 0 Then TblGridCadProdutoCOperacional.MoveFirst
    CmdCustoPrevious.SetFocus
'***********************************************************
    If CmdCustoScroll.Value > CmdCustoScroll.Min Then CmdCustoScroll.Value = CmdCustoScroll.Value - 1
    CmdCustoDisp
'***********************************************************
End Sub
Private Sub CmdCustoNext_Click()
    On Error Resume Next
    If Not TblGridCadProdutoCOperacional.EOF Then TblGridCadProdutoCOperacional.MoveNext
    If DBGridCusto.Row < 0 Then TblGridCadProdutoCOperacional.MoveLast
    CmdCustoNext.SetFocus
'***********************************************************
    If CmdCustoScroll.Value > CmdCustoScroll.Min Then CmdCustoScroll.Value = CmdCustoScroll.Value + 1
    CmdCustoDisp
'***********************************************************
End Sub
Private Sub CmdCustoLast_Click()
    On Error Resume Next
    If Not (TblGridCadProdutoCOperacional.EOF) Then TblGridCadProdutoCOperacional.MoveLast
    CmdCustoLast.SetFocus
'***********************************************************
    CmdCustoScroll.Min = 1
    CmdCustoScroll.Value = CmdCustoScroll.Max
'***********************************************************
End Sub
Private Sub CmdCustoScroll_Scroll()
    On Error Resume Next
    If Not (TblGridCadProdutoCOperacional.EOF) Then TblGridCadProdutoCOperacional.MoveFirst
    For A = 1 To CmdCustoScroll.Value - 1
        If Not TblGridCadProdutoCOperacional.EOF Then TblGridCadProdutoCOperacional.MoveNext
    Next A
    If DBGridCusto.Row < 0 Then TblGridCadProdutoCOperacional.MoveLast
    CmdCustoDisp
End Sub
Private Sub CmdCustoDisp()
   On Error Resume Next
    ColunaCustoSel = DBGridCusto.Columns(DBGridCusto.SelStartCol).DataField
    CmdCusto(2).ToolTipText = "Classificar por " + ColunaCustoSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridCusto(A) = DBGridCusto.Columns(A)
    Next A
 End Sub
Private Sub DBGridCusto_SelChange(Cancel As Integer)
    On Error Resume Next
    ColunaCustoSel = DBGridCusto.Columns(DBGridCusto.SelStartCol).DataField
    CmdCusto(2).ToolTipText = "Classificar por " + ColunaCustoSel
    On Error Resume Next
    For A = 0 To 2
        TxtGridCusto(A) = DBGridCusto.Columns(A)
    Next A
    TxtGridCusto(0).SetFocus
End Sub
Private Sub TxtGridCusto_GotFocus(Index As Integer)
    If Index = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    '---------------------------------------------------------
    TxtGridCusto(Index).SelStart = 0
    TxtGridCusto(Index).SelLength = Len(TxtGridCusto(Index))
    TxtGridCusto(Index).BackColor = &H80000016
    ScrollPosicao = 0
    For A = 0 To Index
        ScrollPosicao = ScrollPosicao + TxtGridCusto(A).Width
    Next A
    ScrollPosicao = ScrollPosicao - 8000
    If ScrollPosicao < 0 Then ScrollPosicao = 0
    ScrollCusto.Value = ScrollPosicao
    FraCustoNavega.Left = -ScrollCusto.Value
End Sub
Private Sub TxtGridCusto_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If Index = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtGridCusto(Index) = ""
            FocoPoint = True
            Set Foco = Me.TxtGridCusto(Index)
            FrmGridCadEmpresa.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtGridCusto_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If Index = 0 And TxtGridCusto(0) = "" Then Unload Me: Exit Sub
        If Index = 0 Then TxtGridCusto(2).SetFocus: Exit Sub
        If Index = 2 Then
            CmdCusto(0).SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
End Sub
Private Sub TxtGridCusto_LostFocus(Index As Integer)
    Dim Masc(2) As String
    Masc(0) = "##"                      'Empresa
    Masc(1) = ""                        'Fantasia
    Masc(2) = "999#,###"                'Percentual
    TxtGridCusto(Index).BackColor = &H80000018
    MensStatusBar ""
    If TxtGridCusto(0) = "" And FocoPoint = False Then
        For A = 0 To 2
            TxtGridCusto(A) = ""
        Next A
        Exit Sub
    End If
    If Len(TxtGridCusto(Index)) <> 0 Then
        MascMsg = "": MascTip = Masc(Index)
        If MascTip <> "" Then
            MascCpo = TxtGridCusto(Index): Mascara: TxtGridCusto(Index) = MascRet
        End If
        If Index = 0 Then
            SQL = " SELECT " + Chr(13)
            SQL = SQL + " CadProdutoCOperacional.Empresa AS " + DBGridCusto.Columns(0).DataField + " , " + Chr(13)
            SQL = SQL + " CadEmpresa.Fantasia AS " + DBGridCusto.Columns(1).DataField + " , " + Chr(13)
            SQL = SQL + " CadProdutoCOperacional.Percentual AS " + DBGridCusto.Columns(2).DataField + "   " + Chr(13)
            SQL = SQL + " FROM  " + Chr(13)
            SQL = SQL + " CadProdutoCOperacional" + " ," + Chr(13)
            SQL = SQL + " CadEmpresa"
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " CadProdutoCOperacional.Empresa = CadEmpresa.Codigo " + Chr(13)
            SQL = SQL + " AND  CadProdutoCOperacional.Empresa = " + MSqlStr(TxtGridCusto(Index))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                For A = 0 To 2
                    If Not (IsNull(TblCons(A))) Then
                        TxtGridCusto(A) = TblCons(A)
                        MascMsg = "": MascTip = Masc(A)
                        If MascTip <> "" Then
                            MascCpo = TxtGridCusto(A): Mascara: TxtGridCusto(A) = MascRet
                        End If
                    Else
                        TxtGridCusto(A) = ""
                    End If
                Next A
            Else
                Set TblCons = Nothing
                SQL = " SELECT * FROM CadEmpresa " + Chr(13)
                SQL = SQL + "WHERE " + Chr(13)
                SQL = SQL + "Codigo = " + MSqlStr(TxtGridCusto(Index))
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                     MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
                     TxtGridCusto(Index).SetFocus
                     Set TblCons = Nothing
                     Exit Sub
                Else
                    TxtGridCusto(Index + 1) = TblCons("Nome")
                End If
            End If
            Set TblCons = Nothing
        End If
    End If
End Sub

