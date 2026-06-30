VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmLivSpedPisCofinsMovDupF 
   Caption         =   "Duplicação do Bloco F"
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
   Icon            =   "FrmLivSpedPisCofinsMovDupF.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame SSFrame1 
      Height          =   6315
      Left            =   90
      TabIndex        =   0
      Top             =   0
      Width           =   11325
      _Version        =   65536
      _ExtentX        =   19976
      _ExtentY        =   11139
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
      Begin VB.CheckBox ChkTodosRegistros 
         Caption         =   "Check1"
         Height          =   225
         Left            =   780
         TabIndex        =   14
         Top             =   1230
         Width           =   225
      End
      Begin VB.CheckBox ChkTodos 
         Caption         =   "Check1"
         Height          =   225
         Left            =   4680
         TabIndex        =   13
         Top             =   1230
         Width           =   225
      End
      Begin VB.ListBox ListaEmpresa 
         Height          =   2460
         Left            =   4620
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   11
         Top             =   1470
         Width           =   3465
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   800
         Left            =   5910
         Picture         =   "FrmLivSpedPisCofinsMovDupF.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Sair"
         Top             =   4890
         Width           =   3600
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   800
         Left            =   1290
         Picture         =   "FrmLivSpedPisCofinsMovDupF.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Duplicar"
         Top             =   4890
         Width           =   3600
      End
      Begin VB.CheckBox ChkF800 
         Caption         =   "F800-Incoporação/Fusão/Cisão"
         Height          =   255
         Left            =   800
         TabIndex        =   8
         Top             =   3750
         Width           =   4155
      End
      Begin VB.CheckBox ChkF700 
         Caption         =   "F700-Deduções Diversas"
         Height          =   255
         Left            =   800
         TabIndex        =   7
         Top             =   3360
         Width           =   4155
      End
      Begin VB.CheckBox ChkF600 
         Caption         =   "F600-Contribuição Retida na Fonte"
         Height          =   255
         Left            =   800
         TabIndex        =   6
         Top             =   2970
         Width           =   4155
      End
      Begin VB.CheckBox ChkF150 
         Caption         =   "F150-Estoque de Abertura"
         Height          =   255
         Left            =   800
         TabIndex        =   5
         Top             =   2610
         Width           =   4155
      End
      Begin VB.CheckBox ChkF130 
         Caption         =   "F130-Aquisição/Contribuição"
         Height          =   255
         Left            =   800
         TabIndex        =   4
         Top             =   2280
         Width           =   4155
      End
      Begin VB.CheckBox ChkF120 
         Caption         =   "F120-Encargos de Depreciação"
         Height          =   255
         Left            =   800
         TabIndex        =   3
         Top             =   1920
         Width           =   4155
      End
      Begin VB.CheckBox ChkF100 
         Caption         =   "F100-Atribuições e Créditos"
         Height          =   255
         Left            =   800
         TabIndex        =   1
         Top             =   1590
         Width           =   4155
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "REGISTROS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   720
         TabIndex        =   15
         Top             =   1200
         Width           =   3465
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "EMPRESAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   4620
         TabIndex        =   12
         Top             =   1200
         Width           =   3465
      End
      Begin VB.Image Image1 
         Height          =   1755
         Left            =   8610
         Picture         =   "FrmLivSpedPisCofinsMovDupF.frx":1A5E
         Stretch         =   -1  'True
         Top             =   1710
         Width           =   2025
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Este Formulário duplica os registros do Bloco F do mês anterior para o mês atual colocando-os no ultimo dia de referência."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   2340
         TabIndex        =   2
         Top             =   390
         Width           =   6345
      End
   End
End
Attribute VB_Name = "FrmLivSpedPisCofinsMovDupF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    CarregaEmpresa
End Sub
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo <> '00' ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub ChkTodosRegistros_Click()
    If ChkTodosRegistros.Value = 1 Then ChkF100.Value = 1 Else ChkF100.Value = 0
    If ChkTodosRegistros.Value = 1 Then ChkF120.Value = 1 Else ChkF120.Value = 0
    If ChkTodosRegistros.Value = 1 Then ChkF130.Value = 1 Else ChkF130.Value = 0
    If ChkTodosRegistros.Value = 1 Then ChkF150.Value = 1 Else ChkF150.Value = 0
    If ChkTodosRegistros.Value = 1 Then ChkF600.Value = 1 Else ChkF600.Value = 0
    If ChkTodosRegistros.Value = 1 Then ChkF700.Value = 1 Else ChkF700.Value = 0
    If ChkTodosRegistros.Value = 1 Then ChkF800.Value = 1 Else ChkF800.Value = 0
End Sub
Private Sub ChkTodos_Click()
    If ChkTodos.Value = 0 Then
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = False
        Next A
    Else
        For A = 0 To ListaEmpresa.ListCount - 1
            ListaEmpresa.Selected(A) = True
        Next A
    End If
    ListaEmpresa.TopIndex = 0
    ListaEmpresa.ListIndex = -1
End Sub
Private Sub CmdImpOk_Click()
    If PLstCount(ListaEmpresa) = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Empresa", vbInformation, "Atenção !!!"
        Me.Show
        Exit Sub
    End If
    '--------------------------------------------------------------------------------
    DataAntMin = MDataPri(MDataAnt(TblWorkEmp("Data")))
    DataAntMax = MDataUlt(MDataAnt(TblWorkEmp("Data")))
    '--------------------------------------------------------------------------------
    DataAtuMin = MDataPri(TblWorkEmp("Data"))
    DataAtuMax = MDataUlt(TblWorkEmp("Data"))
    '--------------------------------------------------------------------------------
    Me.Hide
    Msg = MsgBox("Deseja duplicar registros marcados ???", vbQuestion + vbYesNo, "Atenção !!!")
    Me.Show: DoEvents
    If Msg = vbYes Then
        '****************************************************************************************************************************
        '************************************************* F100 *********************************************************************
        '****************************************************************************************************************************
        If ChkF100.Value = 1 Then
            For Emp = 0 To ListaEmpresa.ListCount - 1
                If ListaEmpresa.Selected(Emp) = True Then
                    SQL = " SELECT COUNT(*) FROM LivSpedPisCofinsF100" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAtuMin) + " AND " + MsqlDat(DataAtuMax) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons(0) = 0 Then
                        SQL = " SELECT MAX(Registro) AS Registro FROM LivSpedPisCofinsF100" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        Registro = TblConsMax("Registro")
                        Set TblConsMax = Nothing
                        '----------------------------------------------------------------------------------------------------
                        SQL = " SELECT * FROM LivSpedPisCofinsF100" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAntMin) + " AND " + MsqlDat(DataAntMax) + Chr(13)
                        SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsLct = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsLct.EOF) Then
                           TblConsLct.MoveFirst
                           While Not (TblConsLct.EOF)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Tmp AS" + Chr(13)
                                SQL = SQL + " SELECT * FROM LivSpedPisCofinsF100" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLct("Registro"))
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                Registro = PFormat(Registro + 1, "##########")
                                '----------------------------------------------------------------------------------------------------
                                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Tmp SET" + Chr(13)
                                SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + " Data = " + MsqlDat(DataAtuMax) + " " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " INSERT INTO LivSpedPisCofinsF100" + Chr(13)
                                SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                TblConsLct.MoveNext
                           Wend
                        End If
                        Set TblConsLct = Nothing
                    End If
                End If
            Next Emp
        End If
        '****************************************************************************************************************************
        '************************************************* F120 *********************************************************************
        '****************************************************************************************************************************
        If ChkF120.Value = 1 Then
            For Emp = 0 To ListaEmpresa.ListCount - 1
                If ListaEmpresa.Selected(Emp) = True Then
                    SQL = " SELECT COUNT(*) FROM LivSpedPisCofinsF120" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAtuMin) + " AND " + MsqlDat(DataAtuMax) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons(0) = 0 Then
                        SQL = " SELECT MAX(Registro) AS Registro FROM LivSpedPisCofinsF120" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        Registro = TblConsMax("Registro")
                        Set TblConsMax = Nothing
                        '----------------------------------------------------------------------------------------------------
                        SQL = " SELECT * FROM LivSpedPisCofinsF120" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAntMin) + " AND " + MsqlDat(DataAntMax) + Chr(13)
                        SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsLct = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsLct.EOF) Then
                           TblConsLct.MoveFirst
                           While Not (TblConsLct.EOF)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Tmp AS" + Chr(13)
                                SQL = SQL + " SELECT * FROM LivSpedPisCofinsF120" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLct("Registro"))
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                Registro = PFormat(Registro + 1, "##########")
                                '----------------------------------------------------------------------------------------------------
                                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Tmp SET" + Chr(13)
                                SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + " Data = " + MsqlDat(DataAtuMax) + " " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " INSERT INTO LivSpedPisCofinsF120" + Chr(13)
                                SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                TblConsLct.MoveNext
                           Wend
                        End If
                        Set TblConsLct = Nothing
                    End If
                End If
            Next Emp
        End If
        '****************************************************************************************************************************
        '************************************************* F130 *********************************************************************
        '****************************************************************************************************************************
        If ChkF130.Value = 1 Then
            For Emp = 0 To ListaEmpresa.ListCount - 1
                If ListaEmpresa.Selected(Emp) = True Then
                    SQL = " SELECT COUNT(*) FROM LivSpedPisCofinsF130" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAtuMin) + " AND " + MsqlDat(DataAtuMax) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons(0) = 0 Then
                        SQL = " SELECT MAX(Registro) AS Registro FROM LivSpedPisCofinsF130" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        Registro = TblConsMax("Registro")
                        Set TblConsMax = Nothing
                        '----------------------------------------------------------------------------------------------------
                        SQL = " SELECT * FROM LivSpedPisCofinsF130" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAntMin) + " AND " + MsqlDat(DataAntMax) + Chr(13)
                        SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsLct = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsLct.EOF) Then
                           TblConsLct.MoveFirst
                           While Not (TblConsLct.EOF)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Tmp AS" + Chr(13)
                                SQL = SQL + " SELECT * FROM LivSpedPisCofinsF130" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLct("Registro"))
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                Registro = PFormat(Registro + 1, "##########")
                                '----------------------------------------------------------------------------------------------------
                                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Tmp SET" + Chr(13)
                                SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + " Data = " + MsqlDat(DataAtuMax) + " " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " INSERT INTO LivSpedPisCofinsF130" + Chr(13)
                                SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                TblConsLct.MoveNext
                           Wend
                        End If
                        Set TblConsLct = Nothing
                    End If
                End If
            Next Emp
        End If
        '****************************************************************************************************************************
        '************************************************* F150 *********************************************************************
        '****************************************************************************************************************************
        If ChkF150.Value = 1 Then
            For Emp = 0 To ListaEmpresa.ListCount - 1
                If ListaEmpresa.Selected(Emp) = True Then
                    SQL = " SELECT COUNT(*) FROM LivSpedPisCofinsF150" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAtuMin) + " AND " + MsqlDat(DataAtuMax) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons(0) = 0 Then
                        SQL = " SELECT MAX(Registro) AS Registro FROM LivSpedPisCofinsF150" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        Registro = TblConsMax("Registro")
                        Set TblConsMax = Nothing
                        '----------------------------------------------------------------------------------------------------
                        SQL = " SELECT * FROM LivSpedPisCofinsF150" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAntMin) + " AND " + MsqlDat(DataAntMax) + Chr(13)
                        SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsLct = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsLct.EOF) Then
                           TblConsLct.MoveFirst
                           While Not (TblConsLct.EOF)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Tmp AS" + Chr(13)
                                SQL = SQL + " SELECT * FROM LivSpedPisCofinsF150" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLct("Registro"))
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                Registro = PFormat(Registro + 1, "##########")
                                '----------------------------------------------------------------------------------------------------
                                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Tmp SET" + Chr(13)
                                SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + " Data = " + MsqlDat(DataAtuMax) + " " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " INSERT INTO LivSpedPisCofinsF150" + Chr(13)
                                SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                TblConsLct.MoveNext
                           Wend
                        End If
                        Set TblConsLct = Nothing
                    End If
                End If
            Next Emp
        End If
        '****************************************************************************************************************************
        '************************************************* F600 *********************************************************************
        '****************************************************************************************************************************
        If ChkF600.Value = 1 Then
            For Emp = 0 To ListaEmpresa.ListCount - 1
                If ListaEmpresa.Selected(Emp) = True Then
                    SQL = " SELECT COUNT(*) FROM LivSpedPisCofinsF600" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAtuMin) + " AND " + MsqlDat(DataAtuMax) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons(0) = 0 Then
                        SQL = " SELECT MAX(Registro) AS Registro FROM LivSpedPisCofinsF600" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        Registro = TblConsMax("Registro")
                        Set TblConsMax = Nothing
                        '----------------------------------------------------------------------------------------------------
                        SQL = " SELECT * FROM LivSpedPisCofinsF600" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAntMin) + " AND " + MsqlDat(DataAntMax) + Chr(13)
                        SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsLct = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsLct.EOF) Then
                           TblConsLct.MoveFirst
                           While Not (TblConsLct.EOF)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Tmp AS" + Chr(13)
                                SQL = SQL + " SELECT * FROM LivSpedPisCofinsF600" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLct("Registro"))
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                Registro = PFormat(Registro + 1, "##########")
                                '----------------------------------------------------------------------------------------------------
                                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Tmp SET" + Chr(13)
                                SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + " Data = " + MsqlDat(DataAtuMax) + " " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " INSERT INTO LivSpedPisCofinsF600" + Chr(13)
                                SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                TblConsLct.MoveNext
                           Wend
                        End If
                        Set TblConsLct = Nothing
                    End If
                End If
            Next Emp
        End If
        '****************************************************************************************************************************
        '************************************************* F700 *********************************************************************
        '****************************************************************************************************************************
        If ChkF700.Value = 1 Then
            For Emp = 0 To ListaEmpresa.ListCount - 1
                If ListaEmpresa.Selected(Emp) = True Then
                    SQL = " SELECT COUNT(*) FROM LivSpedPisCofinsF700" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAtuMin) + " AND " + MsqlDat(DataAtuMax) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons(0) = 0 Then
                        SQL = " SELECT MAX(Registro) AS Registro FROM LivSpedPisCofinsF700" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        Registro = TblConsMax("Registro")
                        Set TblConsMax = Nothing
                        '----------------------------------------------------------------------------------------------------
                        SQL = " SELECT * FROM LivSpedPisCofinsF700" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAntMin) + " AND " + MsqlDat(DataAntMax) + Chr(13)
                        SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsLct = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsLct.EOF) Then
                           TblConsLct.MoveFirst
                           While Not (TblConsLct.EOF)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Tmp AS" + Chr(13)
                                SQL = SQL + " SELECT * FROM LivSpedPisCofinsF700" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLct("Registro"))
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                Registro = PFormat(Registro + 1, "##########")
                                '----------------------------------------------------------------------------------------------------
                                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Tmp SET" + Chr(13)
                                SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + " Data = " + MsqlDat(DataAtuMax) + " " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " INSERT INTO LivSpedPisCofinsF700" + Chr(13)
                                SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                TblConsLct.MoveNext
                           Wend
                        End If
                        Set TblConsLct = Nothing
                    End If
                End If
            Next Emp
        End If
        '****************************************************************************************************************************
        '************************************************* F800 *********************************************************************
        '****************************************************************************************************************************
        If ChkF800.Value = 1 Then
            For Emp = 0 To ListaEmpresa.ListCount - 1
                If ListaEmpresa.Selected(Emp) = True Then
                    SQL = " SELECT COUNT(*) FROM LivSpedPisCofinsF800" + Chr(13)
                    SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAtuMin) + " AND " + MsqlDat(DataAtuMax) + Chr(13)
                    SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons(0) = 0 Then
                        SQL = " SELECT MAX(Registro) AS Registro FROM LivSpedPisCofinsF800" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsMax = AbreTabela.SqlSELECT(SQL)
                        Registro = TblConsMax("Registro")
                        Set TblConsMax = Nothing
                        '----------------------------------------------------------------------------------------------------
                        SQL = " SELECT * FROM LivSpedPisCofinsF800" + Chr(13)
                        SQL = SQL + " WHERE Data BETWEEN " + MsqlDat(DataAntMin) + " AND " + MsqlDat(DataAntMax) + Chr(13)
                        SQL = SQL + " AND Empresa = " + MSqlStr(Left(ListaEmpresa.List(Emp), 2))
                        Set TblConsLct = AbreTabela.SqlSELECT(SQL)
                        If Not (TblConsLct.EOF) Then
                           TblConsLct.MoveFirst
                           While Not (TblConsLct.EOF)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_Tmp AS" + Chr(13)
                                SQL = SQL + " SELECT * FROM LivSpedPisCofinsF800" + Chr(13)
                                SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLct("Registro"))
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                Registro = PFormat(Registro + 1, "##########")
                                '----------------------------------------------------------------------------------------------------
                                SQL = " UPDATE " + "T" + UsuarioCodigo + "_Tmp SET" + Chr(13)
                                SQL = SQL + " Registro = " + MSqlStr(Registro) + "," + Chr(13)
                                SQL = SQL + " Data = " + MsqlDat(DataAtuMax) + " " + Chr(13)
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                SQL = " INSERT INTO LivSpedPisCofinsF800" + Chr(13)
                                SQL = SQL + " SELECT * FROM " + "T" + UsuarioCodigo + "_Tmp"
                                AbreTabela.SqlSELECT (SQL)
                                '----------------------------------------------------------------------------------------------------
                                TblConsLct.MoveNext
                           Wend
                        End If
                        Set TblConsLct = Nothing
                    End If
                End If
            Next Emp
        End If
    End If
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


